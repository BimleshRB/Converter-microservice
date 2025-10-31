from fastapi import FastAPI, File, UploadFile, Form, HTTPException, Header
from fastapi.responses import JSONResponse
from contextlib import asynccontextmanager
import fitz  # PyMuPDF
import pandas as pd
import tempfile
import os
import io
import json
import re
import glob
import traceback
import concurrent.futures
import logging

from imagekitio import ImageKit
from imagekitio.models.UploadFileRequestOptions import UploadFileRequestOptions

# Import settings from our new config file
from config import settings

# --- Logging Setup ---
logging.basicConfig(level=logging.INFO, format="%(asctime)s - %(levelname)s - %(message)s")

# --- Global ImageKit Instance ---
imagekit: ImageKit | None = None

@asynccontextmanager
async def lifespan(app: FastAPI):
    """
    Handles application startup and shutdown events.
    Initializes the ImageKit SDK on startup.
    """
    global imagekit
    logging.info("🚀 Application starting up...")
    try:
        # --- USE SETTINGS FROM config.py ---
        imagekit = ImageKit(
            private_key=settings.IMAGEKIT_PRIVATE_KEY,
            public_key=settings.IMAGEKIT_PUBLIC_KEY,
            url_endpoint=settings.IMAGEKIT_URL_ENDPOINT
        )
        logging.info("✅ ImageKit SDK initialized successfully.")
    except Exception as e:
        logging.fatal(f"❌ FATAL: Could not initialize ImageKit SDK. Error: {e}")
        raise e
    
    yield
    
    logging.info("Application shutting down.")


app = FastAPI(
    title="High-Performance PDF → Excel Microservice",
    lifespan=lifespan
)

# --- Helper Functions ---

def extract_numbers(filename):
    match = re.search(r'Page_(\d+)_Table_(\d+)\.csv', filename)
    if match:
        return int(match.group(1)), int(match.group(2))
    return float('inf'), float('inf')


def merge_csvs(csv_dir: str) -> pd.DataFrame:
    """Efficiently merge sorted CSVs."""
    files = sorted(glob.glob(os.path.join(csv_dir, "Page_*.csv")), key=lambda x: extract_numbers(os.path.basename(x)))
    if not files:
        raise Exception("No CSV files found after extraction.")
    
    master_header = None
    merged_chunks = []

    for idx, f in enumerate(files):
        try:
            df = pd.read_csv(f, on_bad_lines="skip")
            if df.empty:
                continue
            
            if master_header is None:
                master_header = list(df.columns)
            else:
                if len(df.columns) < len(master_header):
                    for i in range(len(df.columns), len(master_header)):
                        df[f"Column_{i}"] = pd.NA
                elif len(df.columns) > len(master_header):
                    df = df.iloc[:, :len(master_header)]
                df.columns = master_header
            
            merged_chunks.append(df)
            
            if idx % 200 == 0 and idx > 0:
                merged_chunks = [pd.concat(merged_chunks, ignore_index=True)]
        except Exception as e:
            logging.warning(f"⚠️ Skipping {f} during merge: {e}")

    if not merged_chunks:
        raise Exception("All extracted CSVs were empty or unreadable.")
        
    return pd.concat(merged_chunks, ignore_index=True)


def extract_page_tables(page_index: int, pdf_path: str, csv_dir: str, skip_pages: set):
    """
    Thread-safe page table extraction.
    Opens its own instance of the PDF for true thread-safety.
    """
    page_num = page_index + 1
    if page_num in skip_pages:
        return 0
    
    doc = None
    try:
        # Each thread opens its own doc instance. No lock needed.
        doc = fitz.open(pdf_path)
        page = doc.load_page(page_index)
        tables = page.find_tables().tables
        if not tables:
            return 0

        count = 0
        for j, table in enumerate(tables):
            data = table.extract()
            if not data or len(data) < 1:
                continue
                
            header = [h if h else f"Column_{i}" for i, h in enumerate(data[0])]
            df_data = data[1:] if len(data) > 1 else []
            
            df = pd.DataFrame(df_data, columns=header)
            df.to_csv(os.path.join(csv_dir, f"Page_{page_num}_Table_{j+1}.csv"), index=False)
            count += 1
        return count
    except Exception as e:
        logging.warning(f"⚠️ Error extracting page {page_num}: {e}")
        return 0
    finally:
        if doc:
            doc.close()


@app.post("/convert")
async def convert_pdf(
    file: UploadFile = File(...),
    pages_to_skip: str = Form(...),
    output_format: str = Form(...),
    authorization: str = Header(None)
):
    logging.info(f"\n📥 Received /convert request for {file.filename}")

    # --- USE SETTINGS FROM config.py ---
    if authorization != f"Bearer {settings.PYTHON_API_KEY}":
        raise HTTPException(status_code=401, detail="Unauthorized")

    if not imagekit:
        logging.error("ImageKit not configured, failing request.")
        raise HTTPException(status_code=500, detail="ImageKit not configured")

    try:
        skip_pages = set(json.loads(pages_to_skip))
    except Exception:
        raise HTTPException(status_code=400, detail="Invalid format for pages_to_skip. Must be a JSON list of numbers, e.g., '[1, 3]'.")

    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            temp_pdf = os.path.join(tmpdir, "input.pdf")
            with open(temp_pdf, "wb") as f:
                f.write(await file.read())

            csv_dir = os.path.join(tmpdir, "csv_files")
            os.makedirs(csv_dir, exist_ok=True)

            try:
                doc = fitz.open(temp_pdf)
                total_pages = doc.page_count
                doc.close() 
            except Exception as e:
                raise HTTPException(status_code=422, detail=f"Could not open PDF. Is it corrupted? Error: {e}")

            logging.info(f"📄 PDF has {total_pages} pages")

            table_count = 0
            max_workers = min(8, os.cpu_count() or 4)

            logging.info(f"⚙️ Extracting tables using {max_workers} threads...")
            with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as executor:
                futures = [
                    executor.submit(extract_page_tables, i, temp_pdf, csv_dir, skip_pages)
                    for i in range(total_pages)
                ]
                for f in concurrent.futures.as_completed(futures):
                    table_count += f.result()

            if table_count == 0:
                raise HTTPException(status_code=422, detail="No tables found in PDF.")

            logging.info(f"Found {table_count} tables. Merging CSVs...")
            final_df = merge_csvs(csv_dir)
            
            if final_df.empty:
                raise HTTPException(status_code=422, detail="Tables were found, but all were empty after processing.")

            buffer = io.BytesIO()

            if output_format == "csv":
                final_df.to_csv(buffer, index=False, encoding="utf-8-sig")
                filename = "output.csv"
                media_type = "text/csv"
            else:
                with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                    final_df.to_excel(writer, index=False, sheet_name="Sheet1")
                filename = "output.xlsx"
                media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

            buffer.seek(0)

            logging.info(f"🚀 Uploading {filename} to ImageKit...")
            
            # Upload the raw buffer directly (more efficient)
            upload_options = UploadFileRequestOptions(folder="/pdf_conversions")
            upload_response = imagekit.upload_file(
                file=buffer,
                file_name=filename,
                options=upload_options
            )

            file_url = getattr(upload_response, "url", None)
            if not file_url and isinstance(upload_response, dict):
                file_url = upload_response.get("url")
            
            if not file_url:
                logging.error(f"ImageKit upload failed. Response: {upload_response}")
                raise HTTPException(status_code=500, detail="ImageKit upload failed: No URL returned")

            logging.info(f"✅ Upload successful: {file_url}")

            return JSONResponse(
                content={
                    "message": "✅ File converted and uploaded successfully.",
                    "fileUrl": file_url,
                    "tablesFound": table_count,
                    "originalFilename": file.filename
                },
                status_code=200
            )

    except HTTPException as he:
        raise he
    except Exception as e:
        logging.error(f"Internal Server Error: {e}")
        traceback.print_exc()
        raise HTTPException(status_code=500, detail=f"Internal Server Error: {e}")
