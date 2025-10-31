from fastapi import FastAPI, File, UploadFile, Form, HTTPException, Header
from fastapi.responses import JSONResponse
from typing import List
import fitz  # PyMuPDF
import pandas as pd
import tempfile
import os
import io
import json
import re
import glob
import traceback
import base64
import concurrent.futures
import threading
from imagekitio import ImageKit
from imagekitio.models.UploadFileRequestOptions import UploadFileRequestOptions

app = FastAPI(title="High-Performance PDF → Excel Microservice")

# --- ImageKit Initialization ---
try:
    imagekit = ImageKit(
        private_key=os.getenv("IMAGEKIT_PRIVATE_KEY"),
        public_key=os.getenv("IMAGEKIT_PUBLIC_KEY"),
        url_endpoint=os.getenv("IMAGEKIT_URL_ENDPOINT")
    )
    print("✅ ImageKit SDK initialized successfully.")
except Exception as e:
    print(f"❌ FATAL: Could not initialize ImageKit SDK. Error: {e}")
    imagekit = None


def extract_numbers(filename):
    match = re.search(r'Page_(\d+)_Table_(\d+)\.csv', filename)
    if match:
        return int(match.group(1)), int(match.group(2))
    return float('inf'), float('inf')


def merge_csvs(csv_dir: str) -> pd.DataFrame:
    """Efficiently merge CSVs."""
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
            print(f"⚠️ Skipping {f}: {e}")

    return pd.concat(merged_chunks, ignore_index=True)


def extract_page_tables(doc, page_index, csv_dir, skip_pages, lock):
    """Thread-safe page table extraction."""
    page_num = page_index + 1
    if page_num in skip_pages:
        return 0
    try:
        with lock:
            page = doc.load_page(page_index)
            tables = page.find_tables().tables
        if not tables:
            return 0

        count = 0
        for j, table in enumerate(tables):
            data = table.extract()
            if not data:
                continue
            header = [h if h else f"Column_{i}" for i, h in enumerate(data[0])]
            df = pd.DataFrame(data[1:], columns=header)
            df.to_csv(os.path.join(csv_dir, f"Page_{page_num}_Table_{j+1}.csv"), index=False)
            count += 1
        return count
    except Exception as e:
        print(f"⚠️ Error extracting page {page_num}: {e}")
        return 0


@app.post("/convert")
async def convert_pdf(
    file: UploadFile = File(...),
    pages_to_skip: str = Form(...),
    output_format: str = Form(...),
    authorization: str = Header(None)
):
    print(f"\n📥 Received /convert request for {file.filename}")

    if authorization != f"Bearer {os.getenv('PYTHON_API_KEY')}":
        raise HTTPException(status_code=401, detail="Unauthorized")

    if not imagekit:
        raise HTTPException(status_code=500, detail="ImageKit not configured")

    try:
        skip_pages = json.loads(pages_to_skip)
        if not isinstance(skip_pages, list):
            raise ValueError
        skip_pages = set(map(int, skip_pages))
    except Exception:
        raise HTTPException(status_code=400, detail="Invalid format for pages_to_skip")

    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            temp_pdf = os.path.join(tmpdir, "input.pdf")
            with open(temp_pdf, "wb") as f:
                f.write(await file.read())

            csv_dir = os.path.join(tmpdir, "csv_files")
            os.makedirs(csv_dir, exist_ok=True)

            # --- Load PDF once ---
            doc = fitz.open(temp_pdf)
            total_pages = doc.page_count
            print(f"📄 PDF loaded: {total_pages} pages")

            table_count = 0
            max_workers = min(8, os.cpu_count() or 4)
            lock = threading.Lock()

            print(f"⚙️ Extracting tables using {max_workers} threads safely...")
            with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as executor:
                futures = [
                    executor.submit(extract_page_tables, doc, i, csv_dir, skip_pages, lock)
                    for i in range(total_pages)
                ]
                for f in concurrent.futures.as_completed(futures):
                    table_count += f.result()

            doc.close()

            if table_count == 0:
                raise HTTPException(status_code=422, detail="No tables found in PDF.")

            final_df = merge_csvs(csv_dir)
            buffer = io.BytesIO()

            if output_format == "csv":
                final_df.to_csv(buffer, index=False, encoding="utf-8-sig")
                filename = "output.csv"
                media_type = "text/csv"
            else:
                with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                    final_df.to_excel(writer, index=False)
                filename = "output.xlsx"
                media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

            buffer.seek(0)

            # --- Upload to ImageKit ---
            print(f"🚀 Uploading {filename} to ImageKit...")
            base64_file = f"data:{media_type};base64," + base64.b64encode(buffer.getvalue()).decode()

            upload_options = UploadFileRequestOptions(folder="/pdf_conversions")
            upload_response = imagekit.upload_file(
                file=base64_file,
                file_name=filename,
                options=upload_options
            )

            file_url = getattr(upload_response, "url", None)
            if not file_url and isinstance(upload_response, dict):
                file_url = upload_response.get("url")
            if not file_url:
                raise HTTPException(status_code=500, detail="ImageKit upload failed: No URL returned")

            print(f"✅ Upload successful: {file_url}")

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
        traceback.print_exc()
        raise HTTPException(status_code=500, detail=f"Internal Server Error: {e}")
