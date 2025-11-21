import io
import uvicorn
import os
import shutil
import subprocess
import tempfile
import uuid
import pymysql.cursors
import zipfile
from typing import Optional, List, Set, Dict, Any, Annotated
from datetime import datetime
import pymysql.cursors
import base64

# FastAPI Imports
from fastapi import FastAPI, File, UploadFile,Body, HTTPException, Query, Form
from fastapi.responses import Response, FileResponse, JSONResponse, StreamingResponse
from fastapi.middleware.cors import CORSMiddleware
from starlette.concurrency import run_in_threadpool 
from pydantic import BaseModel

# Conversion Libraries
from pypdf import PdfReader, PdfWriter,  Transformation
from PIL import Image, ImageChops # Requires 'pip install Pillow'
import fitz 
# Conversion Libraries
from pdf2docx import Converter
import fitz 
import pandas as pd
import pdfplumber
from pptx import Presentation
from pptx.util import Inches
from pathlib import Path
from pypdf import PdfWriter, PdfReader 
import logging
import pymysql.cursors
from typing import Any

# Set up logging
# --- End Imports ---

# --- MARIA DB CONFIGURATION ---
DB_CONFIG = {
    'host': '127.0.0.1',           
    'user': 'app_user',            
    'password': '12345_@_admin',     
    'db': 'my_application_db',
    'charset': 'utf8mb4',
    'cursorclass': pymysql.cursors.DictCursor
}


# --- MariaDB Logging Utility ---
async def save_to_mariadb(endpoint: str, status_code: int, filename_in: str = None, filename_out: str = None, details: str = None):
    """Saves API operation metadata to the MariaDB logs table asynchronously."""
    connection = None
    try:
        # Establish a new connection for the log entry in a separate thread
        connection = await run_in_threadpool(
            lambda: pymysql.connect(**DB_CONFIG)
        )
        
        def execute_insert():
            """Synchronous function to execute the DB insert."""
            with connection.cursor() as cursor:
                sql = """
                INSERT INTO api_logs 
                    (endpoint, status_code, filename_in, filename_out, timestamp, details)
                VALUES 
                    (%s, %s, %s, %s, %s, %s)
                """
                
                now = datetime.now()
                log_details = str(details) if details else None
                
                cursor.execute(sql, (endpoint, status_code, filename_in, filename_out, now, log_details))
            connection.commit()

        # Execute the database operation using the threadpool
        await run_in_threadpool(execute_insert)

    except Exception as e:
        # Log the failure to the console, but do not stop the API request
        print(f"!!! FATAL DB LOGGING ERROR for {endpoint}: {e}")
    finally:
        if connection:
            connection.close()
# --- END MariaDB Logging Utility ---


# --- Configuration and Setup ---

# Initialize the FastAPI application
app = FastAPI(
    title="PDF Utility Service (Watermark & Rotate)",
    description="An API to handle common PDF operations: underlaying a watermark, rotating pages, splitting, and conversions."
)

# --- CORS Configuration ---
origins = ["*"]

app.add_middleware(
    CORSMiddleware,
    allow_origins=origins,
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)
# --- End CORS Configuration ---

class WatermarkRequest(BaseModel):
    pass

# --- Core PDF Logic (Synchronous) ---

def apply_watermark_to_pdf(source_bytes: bytes, watermark_bytes: bytes) -> bytes:
    """Underlays the watermark PDF beneath every page of the source PDF."""
    
    try:
        source_reader = PdfReader(io.BytesIO(source_bytes))
        watermark_reader = PdfReader(io.BytesIO(watermark_bytes))
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Error reading PDF files: {e}")

    if len(source_reader.pages) == 0:
        raise HTTPException(status_code=400, detail="Source PDF contains no pages.")
    
    if len(watermark_reader.pages) == 0:
        raise HTTPException(status_code=400, detail="Watermark PDF contains no pages.")

    watermark_page = watermark_reader.pages[0]
    writer = PdfWriter()

    for page_num in range(len(source_reader.pages)):
        source_page = source_reader.pages[page_num]
        
        # Clone the watermark page to serve as the base layer
        output_page = watermark_page.clone(pdf_dest=writer)
        
        # Merge the original source content on TOP of the watermark
        output_page.merge_page(source_page)
        
        writer.add_page(output_page)

    output_buffer = io.BytesIO()
    writer.write(output_buffer)
    output_buffer.seek(0)
    
    return output_buffer.getvalue()


def rotate_pdf(source_bytes: bytes, angle: int) -> bytes:
    """Rotates all pages of a PDF by the specified angle (90, 180, or 270 degrees)."""
    if angle not in [90, 180, 270]:
        raise HTTPException(status_code=400, detail="Rotation angle must be 90, 180, or 270 degrees.")

    try:
        reader = PdfReader(io.BytesIO(source_bytes))
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Error reading PDF file: {e}")

    writer = PdfWriter()
    
    for page in reader.pages:
        page.rotate(angle)
        writer.add_page(page)

    output_buffer = io.BytesIO()
    writer.write(output_buffer)
    output_buffer.seek(0)
    
    return output_buffer.getvalue()

def roman_to_int(roman: str) -> int:
    """Converts a Roman numeral string to an integer."""
    roman = roman.upper()
    roman_map = {'I': 1, 'V': 5, 'X': 10, 'L': 50, 'C': 100, 'D': 500, 'M': 1000}
    int_val = 0
    prev_val = 0
    
    for char in reversed(roman):
        val = roman_map.get(char, 0)
        if val < prev_val:
            int_val -= val
        else:
            int_val += val
        prev_val = val
        
    if int_val == 0 and roman != "":
        raise ValueError("Invalid Roman numeral character.")
        
    return int_val

def parse_page_range(page_string: str) -> set[int]:
    """Parses a string like '1,3,5-7' or 'i,iii,v-vii' into a set of 0-indexed physical page numbers."""
    page_indices = set()
    parts = page_string.replace(' ', '').split(',')
    
    def part_to_1_indexed_int(p: str) -> int:
        try:
            num = int(p)
            if num < 1: raise ValueError("Page number must be 1 or greater.")
            return num
        except ValueError:
            try:
                num = roman_to_int(p)
                if num < 1: raise ValueError("Roman numeral represents a number less than 1.")
                return num
            except ValueError:
                raise ValueError(f"'{p}' is not a valid Arabic or Roman numeral.")
    
    for part in parts:
        if not part: continue
        
        if '-' in part:
            try:
                start_part, end_part = part.split('-')
                start = part_to_1_indexed_int(start_part)
                end = part_to_1_indexed_int(end_part)

                if start > end: raise ValueError("Start page in range must be less than or equal to end page.")
                    
                for i in range(start - 1, end): page_indices.add(i)
            except ValueError as e:
                raise ValueError(f"Invalid page range: {e}")
        else:
            try:
                page_num = part_to_1_indexed_int(part)
                page_indices.add(page_num - 1)
            except ValueError as e:
                raise ValueError(f"Invalid page number: {e}")
    
    return page_indices

# --- FastAPI Endpoints (with Logging) ---

## PDF Watermark Endpoint

@app.post("/watermark", tags=["PDF Processing"])
async def watermark_pdf(
    source_pdf: UploadFile = File(..., description="The main PDF file to be watermarked."),
    watermark_file: UploadFile = File(..., description="A small PDF file containing the watermark content.")
):
    input_filename = source_pdf.filename
    watermark_filename = watermark_file.filename
    output_filename = f"watermarked_{input_filename}"
    log_status_code = 500
    log_details = "Operation initiated."
    
    try:
        # Read the file contents asynchronously
        source_bytes = await source_pdf.read()
        watermark_bytes = await watermark_file.read()

        # Apply the watermarking logic (runs in FastAPI's threadpool automatically)
        watermarked_bytes = apply_watermark_to_pdf(source_bytes, watermark_bytes)
        
        # SUCCESS PATH
        log_status_code = 200
        log_details = "PDF watermarked successfully."

        # Return the new PDF file
        return Response(
            content=watermarked_bytes,
            media_type="application/pdf",
            headers={
                "Content-Disposition": f"attachment; filename={output_filename}"
            }
        )

    except HTTPException as e:
        log_status_code = e.status_code
        log_details = e.detail
        raise e
    except Exception as e:
        log_details = f"An unexpected error occurred during PDF watermarking: {e}"
        raise HTTPException(status_code=500, detail=log_details)
    finally:
        await save_to_mariadb(
            endpoint="/watermark",
            status_code=log_status_code,
            # Log both input files
            filename_in=f"{input_filename} | Watermark: {watermark_filename}",
            filename_out=output_filename if log_status_code == 200 else None,
            details=log_details
        )

## PDF Rotate Endpoint

@app.post("/rotate", tags=["PDF Processing"])
async def rotate_pdf_endpoint(
    source_pdf: UploadFile = File(..., description="The PDF file to be rotated."),
    angle: int = Query(90, description="The rotation angle in degrees (must be 90, 180, or 270).")
):
    input_filename = source_pdf.filename
    output_filename = f"rotated_{angle}_{input_filename}"
    log_status_code = 500
    log_details = "Operation initiated."
    
    try:
        if angle not in [90, 180, 270]:
            log_status_code = 400
            log_details = "Rotation angle must be 90, 180, or 270 degrees."
            raise HTTPException(status_code=400, detail=log_details)

        source_bytes = await source_pdf.read()

        # Apply the rotation logic (runs in FastAPI's threadpool automatically)
        rotated_bytes = rotate_pdf(source_bytes, angle)

        # SUCCESS PATH
        log_status_code = 200
        log_details = f"PDF rotated by {angle} degrees successfully."

        # Return the new PDF file
        return Response(
            content=rotated_bytes,
            media_type="application/pdf",
            headers={
                "Content-Disposition": f"attachment; filename={output_filename}"
            }
        )

    except HTTPException as e:
        log_status_code = e.status_code
        log_details = e.detail
        raise e
    except Exception as e:
        log_details = f"An unexpected error occurred during PDF rotation: {e}"
        raise HTTPException(status_code=500, detail=log_details)
    finally:
        await save_to_mariadb(
            endpoint="/rotate",
            status_code=log_status_code,
            filename_in=input_filename,
            filename_out=output_filename if log_status_code == 200 else None,
            details=log_details
        )

## JPG to PDF Conversion Endpoint

@app.post("/convert/jpg-to-pdf/", tags=["Conversion Utility"])
async def convert_jpg_to_pdf(
    image_files: List[UploadFile] = File(..., description="One or more JPG files to convert and merge into a PDF.")
):
    if not image_files:
        raise HTTPException(status_code=400, detail="No image files were provided for conversion.")

    input_filenames = ", ".join([f.filename for f in image_files])
    first_file_name = image_files[0].filename.rsplit('.', 1)[0] if image_files[0].filename else "images"
    output_filename = f"{first_file_name}_merged.pdf"
    log_status_code = 500
    log_details = "Operation initiated."

    pdf_buffer = io.BytesIO()
    pdf_document = None
    
    try:
        pdf_document = fitz.open()

        for image_file in image_files:
            if not image_file.content_type in ["image/jpeg", "image/jpg"]:
                log_status_code = 400
                log_details = f"File '{image_file.filename}' is not a JPEG image. Only JPG/JPEG files are supported."
                raise HTTPException(status_code=400, detail=log_details)

            image_bytes = await image_file.read()
            
            # Use PyMuPDF to get image dimensions and create a page
            with fitz.open(stream=image_bytes, filetype="jpeg") as img_doc:
                img_page = img_doc[0]
                rect = img_page.rect
                new_page = pdf_document.new_page(width=rect.width, height=rect.height)
                new_page.insert_image(rect, stream=image_bytes)

        pdf_document.save(pdf_buffer)
        pdf_buffer.seek(0)
        
        # SUCCESS PATH
        log_status_code = 200
        log_details = f"Converted and merged {len(image_files)} JPG files into PDF successfully."

        return Response(
            content=pdf_buffer.read(), 
            media_type='application/pdf',
            headers={"Content-Disposition": f"attachment; filename={output_filename}"}
        )

    except HTTPException as e:
        log_status_code = e.status_code
        log_details = e.detail
        raise e
    except Exception as e:
        log_details = f"An error occurred during JPG to PDF conversion: {e}"
        raise HTTPException(status_code=500, detail=log_details)
    finally:
        if pdf_document and not pdf_document.is_closed: pdf_document.close()
        await save_to_mariadb(
            endpoint="/convert/jpg-to-pdf/",
            status_code=log_status_code,
            filename_in=input_filenames,
            filename_out=output_filename if log_status_code == 200 else None,
            details=log_details
        )

## DOCX/DOC to PDF Conversion Endpoint

SOFFICE_PATH = r"C:\Program Files\LibreOffice\program\soffice.exe"

@app.post("/convert/", tags=["Conversion"])
async def convert_doc_to_pdf(doc_file: UploadFile = File(...)):
    input_filename = doc_file.filename
    output_filename_base = os.path.splitext(input_filename)[0] + ".pdf"
    log_status_code = 500
    log_details = "Operation initiated."
    
    # Check if the configured soffice path exists before attempting conversion
    if not os.path.exists(SOFFICE_PATH):
        log_details = f"SOFFICE executable not found. Path: {SOFFICE_PATH}"
        raise HTTPException(status_code=500, detail=log_details)
    
    try:
        # 1. Create a secure, unique temporary directory for this request
        with tempfile.TemporaryDirectory() as temp_dir:
            
            unique_id = str(uuid.uuid4())
            file_suffix = os.path.splitext(doc_file.filename)[-1] if doc_file.filename else ".docx"
            input_filename_temp = f"input_{unique_id}{file_suffix}"
            
            input_filepath = os.path.join(temp_dir, input_filename_temp)
            output_filepath = os.path.join(temp_dir, os.path.splitext(input_filename_temp)[0] + ".pdf")

            # 2. Save the uploaded file to the temporary directory
            with open(input_filepath, "wb") as f_out:
                shutil.copyfileobj(doc_file.file, f_out)

            # 3. Convert the file to PDF using LibreOffice (soffice)
            conversion_command = [
                SOFFICE_PATH, 
                '--headless', 
                '--convert-to', 
                'pdf', 
                input_filepath, 
                '--outdir', 
                temp_dir
            ]
            
            # Execute the command (runs in FastAPI's threadpool automatically)
            result = subprocess.run(
                conversion_command, 
                capture_output=True, 
                text=True, 
                check=True
            )
            
            # 4. Check if the PDF file exists after conversion
            if not os.path.exists(output_filepath):
                log_details = f"PDF conversion failed silently. Soffice Output: {result.stdout}, Stderr: {result.stderr}"
                raise HTTPException(status_code=500, detail=log_details)

            # 5. Read the generated PDF into memory
            with open(output_filepath, 'rb') as f_pdf:
                pdf_content = f_pdf.read()

            # SUCCESS PATH
            log_status_code = 200
            log_details = "Document to PDF conversion successful."
            
            # 6. Return the PDF content as a response
            return Response(
                content=pdf_content, 
                media_type='application/pdf',
                headers={"Content-Disposition": f"attachment; filename={output_filename_base}"}
            )

    except subprocess.CalledProcessError as e:
        log_details = f"Conversion process failed. Soffice returned an error. Stderr: {e.stderr}"
        log_status_code = 500
        raise HTTPException(status_code=500, detail=log_details)
    except HTTPException as e:
        log_status_code = e.status_code
        log_details = e.detail
        raise e
    except Exception as e:
        log_details = f"An unexpected error occurred: {e}"
        log_status_code = 500
        raise HTTPException(status_code=500, detail=log_details)
    finally:
        await save_to_mariadb(
            endpoint="/convert/",
            status_code=log_status_code,
            filename_in=input_filename,
            filename_out=output_filename_base if log_status_code == 200 else None,
            details=log_details
        )


## PDF Split Endpoint

@app.post("/split/", tags=["PDF Utility"])
async def split_pdf(
    pdf_file: UploadFile = File(..., description="The PDF file to split"),
    pages: str = Form(..., description="Comma-separated list of 1-indexed page numbers/ranges (e.g., '1,3,5-7' or 'i,iii,v-vii')")
):
    input_filename = pdf_file.filename
    base_name = input_filename.rsplit('.', 1)[0]
    output_filename = f"{base_name}_split.pdf"
    log_status_code = 500
    log_details = "Operation initiated."

    try:
        # 1. Parse the desired page range
        desired_page_indices = parse_page_range(pages)

        # 2. Read the uploaded PDF file content into a memory stream
        pdf_content = await pdf_file.read()
        pdf_stream = io.BytesIO(pdf_content)

        # 3. Initialize PDF reader and writer
        reader = PdfReader(pdf_stream)
        writer = PdfWriter()
        total_pages = len(reader.pages)
        
        if not desired_page_indices:
             raise HTTPException(status_code=400, detail="No valid pages were specified for splitting.")

        # 4. Iterate over desired pages and add them to the writer
        for index in sorted(desired_page_indices):
            if index >= total_pages:
                log_status_code = 400
                log_details = f"Requested page {index + 1} (physical page) is out of bounds. PDF has {total_pages} pages."
                raise HTTPException(status_code=400, detail=log_details)
            
            writer.add_page(reader.pages[index])

        # 5. Write the new PDF content to an output memory stream
        output_stream = io.BytesIO()
        writer.write(output_stream)
        output_stream.seek(0)
        
        # SUCCESS PATH
        log_status_code = 200
        log_details = f"PDF split successfully. Extracted {len(desired_page_indices)} pages from the range: {pages}."

        # 6. Return the new PDF content
        return Response(
            content=output_stream.read(), 
            media_type='application/pdf',
            headers={"Content-Disposition": f"attachment; filename={output_filename}"}
        )

    except ValueError as e:
        log_status_code = 400
        log_details = f"Invalid page format: {e}"
        raise HTTPException(status_code=400, detail=log_details)
    except HTTPException as e:
        log_status_code = e.status_code
        log_details = e.detail
        raise e
    except Exception as e:
        log_details = f"An error occurred while splitting the PDF: {e}"
        raise HTTPException(status_code=500, detail=log_details)
    finally:
        await save_to_mariadb(
            endpoint="/split/",
            status_code=log_status_code,
            filename_in=input_filename,
            filename_out=output_filename if log_status_code == 200 else None,
            details=f"Pages: {pages}. {log_details}"
        )


# --- FastAPI Initialization ---
app = FastAPI(
    title="Multi-Format Conversion Service",
    description="A service for converting between PDF, DOCX, XLSX, and PPTX formats."
)

# Configure CORS
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

TEMP_DIR = tempfile.gettempdir()
# print(f"Temporary file storage location: {TEMP_DIR}") # Removed for clean output

# --- Utility for sync file removal ---
def sync_remove_file(path):
    """Synchronous function to safely remove a file."""
    if os.path.exists(path):
        try:
            os.remove(path)
        except Exception as e:
            print(f"WARNING: Failed to remove temporary input file {path}. Error: {e}")

# --- Core DOCX Conversion Function (Synchronous) ---
def convert_pdf_to_docx_sync(input_pdf_path: str, output_docx_path: str) -> str:
    cv = None 
    try:
        cv = Converter(input_pdf_path)
        cv.convert(output_docx_path, start=0, end=None)
        return output_docx_path
    except Exception as e:
        print(f"Conversion failed: {e}")
        raise RuntimeError(f"PDF to DOCX conversion failed: {str(e)}")
    finally:
        if cv:
            cv.close()


# ----------------------------------------------------------------------
# API ENDPOINTS (MODIFIED FOR LOGGING)
# ----------------------------------------------------------------------

# --- PDF to JPG Conversion Endpoint ---
@app.post("/convert/pdf-to-jpg/", tags=["Conversion Utility"])
async def convert_pdf_to_jpg(
    pdf_file: UploadFile = File(..., description="PDF file to convert to JPG images.")
):
    input_filename = pdf_file.filename
    base_name = input_filename.rsplit('.', 1)[0]
    output_filename = f"{base_name}_images.zip"
    log_status_code = 500
    log_details = "Conversion initiated."
    pdf_document = None

    try:
        pdf_content = await pdf_file.read()
        pdf_stream = io.BytesIO(pdf_content)
        zip_buffer = io.BytesIO()
        
        pdf_document = fitz.open(stream=pdf_stream.read(), filetype="pdf")
        
        if pdf_document.page_count == 0:
            log_status_code = 400
            log_details = "The uploaded PDF contains no pages."
            raise HTTPException(status_code=400, detail=log_details)

        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zipf:
            for page_num in range(pdf_document.page_count):
                page = pdf_document.load_page(page_num)
                zoom = 3.0
                matrix = fitz.Matrix(zoom, zoom)
                pix = page.get_pixmap(matrix=matrix, alpha=False)
                # Ensure jpg_quality is used correctly for JPEG output
                image_bytes = pix.tobytes("jpeg", jpg_quality=90)
                
                image_filename = f"{base_name}_page_{page_num + 1}.jpg"
                zipf.writestr(image_filename, image_bytes)
        
        zip_buffer.seek(0)
        
        # SUCCESS PATH
        log_status_code = 200
        log_details = f"PDF converted to {pdf_document.page_count} JPG images successfully."

        return Response(
            content=zip_buffer.read(), 
            media_type='application/zip',
            headers={"Content-Disposition": f"attachment; filename={output_filename}"}
        )

    except HTTPException as e:
        log_details = e.detail
        raise e
        
    except Exception as e:
        log_details = f"Internal Server Error during PDF to JPG conversion: {e}"
        log_status_code = 500
        raise HTTPException(status_code=500, detail=log_details)
        
    finally:
        if pdf_document and not pdf_document.is_closed: pdf_document.close()
        await save_to_mariadb(
            endpoint="/convert/pdf-to-jpg/",
            status_code=log_status_code,
            filename_in=input_filename,
            filename_out=output_filename if log_status_code == 200 else None,
            details=log_details
        )


# --- PDF to Excel Conversion Endpoint ---
@app.post("/convert/pdf-to-excel/", tags=["Conversion Utility"])
async def convert_pdf_to_excel(
    pdf_file: UploadFile = File(..., description="PDF file containing structured tables.")
):
    input_filename = pdf_file.filename
    base_name = input_filename.rsplit('.', 1)[0]
    output_filename = f"{base_name}_extracted_data_plumber.xlsx"
    log_status_code = 500
    log_details = "Conversion initiated."
    all_tables = []

    try:
        pdf_content = await pdf_file.read()
        pdf_stream = io.BytesIO(pdf_content)

        with pdfplumber.open(pdf_stream) as pdf:
            for page_num, page in enumerate(pdf.pages, start=1):
                tables = page.extract_tables()
                for t_index, table in enumerate(tables):
                    if table:
                        df = pd.DataFrame(table)
                        df["Page"] = page_num
                        df["Table"] = t_index + 1
                        all_tables.append(df)

        if not all_tables:
            log_status_code = 404
            log_details = "No tables could be extracted from the PDF file."
            raise HTTPException(status_code=404, detail=log_details)

        output_stream = io.BytesIO()
        with pd.ExcelWriter(output_stream, engine='openpyxl') as writer:
            for i, df in enumerate(all_tables):
                df_cleaned = df.dropna(axis=1, how='all').dropna(axis=0, how='all')
                sheet_name = f"Table_{i+1}"
                df_cleaned.to_excel(writer, sheet_name=sheet_name, index=False)
            
        output_stream.seek(0)
        
        # SUCCESS PATH
        log_status_code = 200
        log_details = f"Extracted {len(all_tables)} tables into Excel successfully."

        return Response(
            content=output_stream.read(), 
            media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            headers={"Content-Disposition": f"attachment; filename={output_filename}"}
        )

    except HTTPException as e:
        log_details = e.detail
        raise e
        
    except Exception as e:
        log_details = f"Internal Server Error during PDF to Excel conversion: {e}"
        log_status_code = 500
        raise HTTPException(status_code=500, detail=log_details)
        
    finally:
        await save_to_mariadb(
            endpoint="/convert/pdf-to-excel/",
            status_code=log_status_code,
            filename_in=input_filename,
            filename_out=output_filename if log_status_code == 200 else None,
            details=log_details
        )


# --- PDF to PPTX Conversion Endpoint ---
@app.post("/convert/pdf-to-pptx/", tags=["Conversion Utility"])
async def convert_pdf_to_pptx(
    pdf_file: UploadFile = File(..., description="PDF file to convert to a presentation.")
):
    input_filename = pdf_file.filename
    base_name = input_filename.rsplit('.', 1)[0]
    output_filename = f"{base_name}_presentation.pptx"
    log_status_code = 500
    log_details = "Conversion initiated."
    pdf_document = None

    try:
        pdf_content = await pdf_file.read()
        pdf_stream = io.BytesIO(pdf_content)

        prs = Presentation()
        blank_slide_layout = prs.slide_layouts[6] 

        pdf_document = fitz.open(stream=pdf_stream.read(), filetype="pdf")
        
        if pdf_document.page_count == 0:
            log_status_code = 400
            log_details = "The uploaded PDF contains no pages."
            raise HTTPException(status_code=400, detail=log_details)

        for page_num in range(pdf_document.page_count):
            page = pdf_document.load_page(page_num)
            zoom = 2.0 
            matrix = fitz.Matrix(zoom, zoom)
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            image_bytes = pix.tobytes("png")
            image_stream = io.BytesIO(image_bytes)

            slide = prs.slides.add_slide(blank_slide_layout)
            slide_width = prs.slide_width
            slide_height = prs.slide_height

            slide.shapes.add_picture(
                image_stream, 
                left=0, 
                top=0, 
                width=slide_width, 
                height=slide_height 
            )

        output_stream = io.BytesIO()
        prs.save(output_stream)
        output_stream.seek(0)
        
        # SUCCESS PATH
        log_status_code = 200
        log_details = f"PDF converted to PPTX with {pdf_document.page_count} slides successfully."

        return Response(
            content=output_stream.read(), 
            media_type='application/vnd.openxmlformats-officedocument.presentationml.presentation',
            headers={"Content-Disposition": f"attachment; filename={output_filename}"}
        )

    except HTTPException as e:
        log_details = e.detail
        raise e
        
    except Exception as e:
        log_details = f"Internal Server Error during PDF to PPTX conversion: {e}"
        log_status_code = 500
        raise HTTPException(status_code=500, detail=log_details)
        
    finally:
        if pdf_document and not pdf_document.is_closed: pdf_document.close()
        await save_to_mariadb(
            endpoint="/convert/pdf-to-pptx/",
            status_code=log_status_code,
            filename_in=input_filename,
            filename_out=output_filename if log_status_code == 200 else None,
            details=log_details
        )


# --- PDF to DOCX Conversion Endpoint ---
@app.post("/api/convert/pdf-to-docx", tags=["Conversion Utility"])
async def convert_document(file: UploadFile = File(..., description="The PDF file to convert")):
    input_filename = file.filename
    base_name = os.path.splitext(input_filename)[0]
    output_filename = f"{base_name}_converted.docx"
    log_status_code = 500
    log_details = "Conversion initiated."
    
    input_temp_path = None
    output_temp_path = None

    try:
        if not file.filename.lower().endswith('.pdf'):
            log_status_code = 400
            log_details = "Only PDF files are accepted."
            raise HTTPException(status_code=400, detail=log_details)

        unique_id = os.urandom(8).hex()
        input_temp_path = os.path.join(TEMP_DIR, f"{unique_id}_input.pdf")
        output_temp_path = os.path.join(TEMP_DIR, f"{unique_id}_output.docx")

        content = await file.read()
        with open(input_temp_path, "wb") as f:
            f.write(content)

        converted_path = await run_in_threadpool(
            convert_pdf_to_docx_sync, 
            input_temp_path, 
            output_temp_path
        )
        
        if not converted_path or not os.path.exists(converted_path):
            log_details = "Conversion process failed unexpectedly. Output file missing."
            raise HTTPException(status_code=500, detail=log_details)

        # Cleanup input file (must happen before returning the response)
        await run_in_threadpool(sync_remove_file, input_temp_path)
        input_temp_path = None # Mark as cleaned

        # SUCCESS PATH
        log_status_code = 200
        log_details = "PDF to DOCX conversion successful."
        
        # FileResponse handles streaming and deleting the output file after transfer
        return FileResponse(
            path=converted_path,
            filename=output_filename,
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )

    except RuntimeError as e:
        log_details = f"Conversion Error: {str(e)}"
        log_status_code = 500
        raise HTTPException(status_code=500, detail=log_details)
        
    except HTTPException as e:
        log_details = e.detail
        raise e
        
    except Exception as e:
        log_details = f"An unexpected server error occurred: {e}"
        log_status_code = 500
        raise HTTPException(status_code=500, detail=log_details)
        
    finally:
        # Cleanup temporary files if they were created but not handled by the success path
        if input_temp_path: await run_in_threadpool(sync_remove_file, input_temp_path)
        # Note: output_temp_path is managed by FileResponse's cleanup hook on success
        
        # Log the operation
        await save_to_mariadb(
            endpoint="/api/convert/pdf-to-docx",
            status_code=log_status_code,
            filename_in=input_filename,
            # The FileResponse object handles cleanup and the log will fire before file delete, 
            # so we can use the intended output name here.
            filename_out=output_filename if log_status_code == 200 else None,
            details=log_details
        )


# --- PPTX to PDF Conversion Endpoint ---
@app.post("/convert/pptx-to-pdf/", tags=["Conversion Utility"])
async def convert_pptx_to_pdf(
    pptx_file: UploadFile = File(..., description="PowerPoint file (.pptx) to convert to PDF.")
):
    input_filename = pptx_file.filename
    base_name = input_filename.rsplit('.', 1)[0]
    output_filename = f"{base_name}.pdf"
    log_status_code = 500
    log_details = "Conversion initiated."
    
    pptx_content = await pptx_file.read()
    
    with tempfile.TemporaryDirectory() as temp_dir:
        unique_id = str(uuid.uuid4())
        input_path = os.path.join(temp_dir, f"input_{unique_id}.pptx")
        output_path = os.path.join(temp_dir, f"input_{unique_id}.pdf")
        
        try:
            with open(input_path, "wb") as f:
                f.write(pptx_content)
            
            # NOTE: Assumes LibreOffice path is correct. User may need to adjust.
            conversion_command = [
                'C:\\Program Files\\LibreOffice\\program\\soffice.exe',
                '--headless', 
                '--convert-to', 'pdf', 
                input_path, 
                '--outdir', temp_dir
            ]
            
            # Use run_in_threadpool for the blocking subprocess call
            result = await run_in_threadpool(
                subprocess.run,
                conversion_command,
                capture_output=True,
                check=True,
                text=True
            )
            
            if not os.path.exists(output_path):
                log_details = f"Conversion process completed, but PDF file was not created. Soffice Output: {result.stderr or result.stdout}"
                raise HTTPException(status_code=500, detail=log_details)

            with open(output_path, "rb") as f:
                pdf_data = f.read()

            # SUCCESS PATH
            log_status_code = 200
            log_details = "PPTX to PDF conversion successful."

            return Response(
                content=pdf_data, 
                media_type='application/pdf',
                headers={"Content-Disposition": f"attachment; filename={output_filename}"}
            )

        except FileNotFoundError as e:
            log_status_code = 500
            log_details = "Conversion tool (soffice/LibreOffice) not found. Check installation and path."
            raise HTTPException(status_code=500, detail=log_details)
            
        except subprocess.CalledProcessError as e:
            log_status_code = 500
            log_details = f"Conversion failed by LibreOffice. Stderr: {e.stderr.strip()}"
            raise HTTPException(status_code=500, detail=log_details)
            
        except HTTPException as e:
            # Re-raise explicit HTTP errors
            log_details = e.detail
            raise e
            
        except Exception as e:
            log_details = f"An unexpected error occurred during PPTX to PDF conversion: {e}"
            log_status_code = 500
            raise HTTPException(status_code=500, detail=log_details)
            
        finally:
            # The TemporaryDirectory context manager handles cleanup of input/output files.
            await save_to_mariadb(
                endpoint="/convert/pptx-to-pdf/",
                status_code=log_status_code,
                filename_in=input_filename,
                filename_out=output_filename if log_status_code == 200 else None,
                details=log_details
            )


# --- Health Check Endpoint (Unchanged) ---
@app.get("/")
async def root():
    return {"message": "Welcome to the Conversion API. Conversion endpoints are available under /convert/ or /api/convert/."}


# --- Run Instructions ---
if __name__ == '__main__':
    # Running on port 8000 for consistency
    uvicorn.run(app, host="127.0.0.1", port=8000)


# --- Utility Function for Page Index Parsing (UNCHANGED) ---
def parse_page_indices(index_str: str, max_pages: int) -> List[int]:
    """
    Parses a comma-separated string of 1-based page indices and returns a list of 0-based indices.
    """
    selected_0_based_indices = []
    
    parts = [p.strip() for p in index_str.split(',') if p.strip()]

    for part in parts:
        try:
            if '-' in part:
                start_str, end_str = part.split('-')
                start = int(start_str)
                end = int(end_str)
                
                if start > end:
                    start, end = end, start
                    
                for page_num in range(start, end + 1):
                    selected_0_based_indices.append(page_num - 1)
            else:
                page_num = int(part)
                selected_0_based_indices.append(page_num - 1)

        except ValueError:
            raise HTTPException(status_code=400, detail=f"Invalid page index format: '{part}'. Use integers or ranges (e.g., '3, 5-7').")

    valid_indices = []
    for index in selected_0_based_indices:
        if 0 <= index < max_pages:
            if index not in valid_indices: 
                valid_indices.append(index)
        else:
            raise HTTPException(status_code=400, detail=f"Page number {index + 1} is out of the valid range (1 to {max_pages}).")

    return valid_indices


# ----------------------------------------------------------------------
# API ENDPOINTS (MODIFIED FOR LOGGING)
# ----------------------------------------------------------------------

# --- PDF Unlocking Endpoint ---
@app.post("/unlock_pdf", summary="Unlock Password-Protected PDF", tags=["PDF Manipulation"])
async def unlock_pdf_endpoint(
    protected_pdf: UploadFile = File(..., description="The password-protected PDF file to unlock."),
    password: str = Form(..., description="The password required to unlock the PDF.")
):
    input_filename = protected_pdf.filename
    output_filename = f"unlocked_{input_filename}"
    log_status_code = 500
    log_details = "Unlock operation initiated."

    try:
        pdf_bytes = await protected_pdf.read()
        
        try:
            doc = fitz.open("pdf", pdf_bytes)
        except Exception as e:
            log_status_code = 400
            log_details = f"Invalid PDF file: {e}"
            raise HTTPException(status_code=400, detail=log_details)

        if doc.needs_pass:
            if not doc.authenticate(password):
                doc.close()
                log_status_code = 401
                log_details = "Invalid password provided."
                raise HTTPException(status_code=401, detail=log_details)
        else:
            doc.close()
            log_status_code = 400
            log_details = "The uploaded PDF is not encrypted."
            raise HTTPException(status_code=400, detail=log_details)
            
        try:
            output_buffer = io.BytesIO(doc.tobytes())
        finally:
            doc.close()
            output_buffer.seek(0)

        # SUCCESS PATH
        log_status_code = 200
        log_details = "PDF unlocked successfully."
        
        return Response(
            content=output_buffer.getvalue(),
            media_type="application/pdf",
            headers={"Content-Disposition": f"attachment; filename={output_filename}"}
        )

    except HTTPException as e:
        # If an HTTPException was raised, log details are already set
        raise e
            
    except Exception as e:
        # Catch unexpected errors
        log_details = f"Internal Server Error during unlock: {str(e)}"
        log_status_code = 500
        raise HTTPException(status_code=500, detail=log_details)
        
    finally:
        await save_to_mariadb(
            endpoint="/unlock_pdf",
            status_code=log_status_code,
            filename_in=input_filename,
            filename_out=output_filename if log_status_code == 200 else None,
            details=log_details
        )


# --- PDF Organization Endpoint ---
@app.post("/organize_pdf", summary="Sort, Reorder, and Delete Pages", tags=["PDF Manipulation"])
async def organize_pdf_endpoint(
    source_pdf: UploadFile = File(..., description="The PDF file to reorganize."),
    page_order: str = Form(..., description="Comma-separated list of 1-based page numbers in the desired final order (e.g., '3, 1, 5-7, 2'). Omitted pages are deleted.")
):
    input_filename = source_pdf.filename
    output_filename = f"organized_{input_filename}"
    log_status_code = 500
    log_details = "Organization operation initiated."
    doc = None
    new_doc = None

    try:
        pdf_bytes = await source_pdf.read()
        
        try:
            doc = fitz.open("pdf", pdf_bytes)
        except Exception as e:
            log_status_code = 400
            log_details = f"Invalid PDF file: {e}"
            raise HTTPException(status_code=400, detail=log_details)

        if doc.page_count == 0:
            log_status_code = 400
            log_details = "Source PDF contains no pages."
            raise HTTPException(status_code=400, detail=log_details)
            
        max_pages = doc.page_count
        
        ordered_0_based_indices = parse_page_indices(page_order, max_pages)
        
        new_doc = fitz.open()
        
        for index in ordered_0_based_indices:
            new_doc.insert_pdf(doc, from_page=index, to_page=index)

        output_buffer = io.BytesIO(new_doc.tobytes())
        output_buffer.seek(0)
        
        # SUCCESS PATH
        log_status_code = 200
        log_details = f"PDF organized successfully. Final page order: {page_order}"
        
        return Response(
            content=output_buffer.getvalue(),
            media_type="application/pdf",
            headers={"Content-Disposition": f"attachment; filename={output_filename}"}
        )

    except HTTPException as e:
        raise e
            
    except Exception as e:
        log_details = f"Internal Server Error during organization: {str(e)}"
        log_status_code = 500
        raise HTTPException(status_code=500, detail=log_details)
        
    finally:
        if doc and not doc.is_closed: doc.close()
        if new_doc and not new_doc.is_closed: new_doc.close()
        await save_to_mariadb(
            endpoint="/organize_pdf",
            status_code=log_status_code,
            filename_in=input_filename,
            filename_out=output_filename if log_status_code == 200 else None,
            details=log_details
        )


# --- PDF Repair Endpoint ---
@app.post("/repair_pdf", summary="Attempt to Repair a Corrupt PDF", tags=["PDF Manipulation"])
async def repair_pdf_endpoint(
    corrupt_pdf: UploadFile = File(..., description="The damaged or corrupt PDF file to attempt repair on.")
):
    input_filename = corrupt_pdf.filename
    output_filename = f"repaired_{input_filename}"
    log_status_code = 500
    log_details = "Repair operation initiated."
    doc = None

    try:
        pdf_bytes = await corrupt_pdf.read()
        
        try:
            # Opening with fitz attempts a repair
            doc = fitz.open("pdf", pdf_bytes)
        except Exception as e:
            log_status_code = 400
            log_details = f"Failed to read the PDF. It may be too severely corrupted. Error: {e}"
            raise HTTPException(status_code=400, detail=log_details)

        if doc.page_count == 0:
            log_status_code = 400
            log_details = "Could not recover any pages from the source PDF."
            raise HTTPException(status_code=400, detail=log_details)
            
        output_buffer = io.BytesIO(doc.tobytes())
        output_buffer.seek(0)

        # SUCCESS PATH
        log_status_code = 200
        log_details = "PDF repair attempt completed successfully."
        
        return Response(
            content=output_buffer.getvalue(),
            media_type="application/pdf",
            headers={"Content-Disposition": f"attachment; filename={output_filename}"}
        )
        
    except HTTPException as e:
        raise e
            
    except Exception as e:
        log_details = f"Internal Server Error during repair: {str(e)}"
        log_status_code = 500
        raise HTTPException(status_code=500, detail=log_details)
        
    finally:
        if doc and not doc.is_closed: doc.close()
        await save_to_mariadb(
            endpoint="/repair_pdf",
            status_code=log_status_code,
            filename_in=input_filename,
            filename_out=output_filename if log_status_code == 200 else None,
            details=log_details
        )


# --- PDF Page Numbering Endpoint ---
@app.post("/add_page_numbers", summary="Add Page Numbers (Footer)", tags=["PDF Manipulation"])
async def add_page_numbers_endpoint(
    source_pdf: UploadFile = File(..., description="The PDF file to add page numbers to.")
):
    input_filename = source_pdf.filename
    output_filename = f"numbered_{input_filename}"
    log_status_code = 500
    log_details = "Page numbering initiated."
    doc = None

    try:
        pdf_bytes = await source_pdf.read()
        
        try:
            doc = fitz.open("pdf", pdf_bytes)
        except Exception as e:
            log_status_code = 400
            log_details = f"Invalid PDF file: {e}"
            raise HTTPException(status_code=400, detail=log_details)

        if doc.page_count == 0:
            log_status_code = 400
            log_details = "Source PDF contains no pages."
            raise HTTPException(status_code=400, detail=log_details)
            
        max_pages = doc.page_count

        for i, page in enumerate(doc):
            page_num = i + 1
            text_to_add = f"Page {page_num} of {max_pages}"
            rect = page.rect
            x_pos = rect.width - 150 
            y_pos = rect.height - 30 
            point = fitz.Point(x_pos, y_pos)
            
            page.insert_text(
                point, 
                text_to_add, 
                fontname="helv", 
                fontsize=10, 
                color=(0, 0, 0)
            )

        output_buffer = io.BytesIO(doc.tobytes())
        output_buffer.seek(0)

        # SUCCESS PATH
        log_status_code = 200
        log_details = "Page numbers added successfully."

        return Response(
            content=output_buffer.getvalue(),
            media_type="application/pdf",
            headers={"Content-Disposition": f"attachment; filename={output_filename}"}
        )

    except HTTPException as e:
        raise e
            
    except Exception as e:
        log_details = f"Internal Server Error during numbering: {str(e)}"
        log_status_code = 500
        raise HTTPException(status_code=500, detail=log_details)
        
    finally:
        if doc and not doc.is_closed: doc.close()
        await save_to_mariadb(
            endpoint="/add_page_numbers",
            status_code=log_status_code,
            filename_in=input_filename,
            filename_out=output_filename if log_status_code == 200 else None,
            details=log_details
        )


# --- PDF Scanning Endpoint (Converts to Images) ---
@app.post("/scan_pdf", summary="Convert PDF Pages to Images (Scan)", tags=["PDF Manipulation"])
async def scan_pdf_endpoint(
    source_pdf: UploadFile = File(..., description="The PDF file to convert to images."),
    image_format: str = Form("png", description="Output image format: 'png' or 'jpeg'. Use 'png' for lossless quality.")
):
    input_filename = source_pdf.filename
    base_name = os.path.splitext(input_filename)[0]
    output_filename = f"scanned_{base_name}.zip"
    log_status_code = 500
    log_details = "Scanning operation initiated."
    doc = None

    try:
        image_format = image_format.lower()
        if image_format not in ["png", "jpeg", "jpg"]:
            log_status_code = 400
            log_details = "Invalid image format. Choose 'png' or 'jpeg'."
            raise HTTPException(status_code=400, detail=log_details)
        
        pdf_bytes = await source_pdf.read()
        
        try:
            doc = fitz.open("pdf", pdf_bytes)
        except Exception as e:
            log_status_code = 400
            log_details = f"Invalid PDF file: {e}"
            raise HTTPException(status_code=400, detail=log_details)

        if doc.page_count == 0:
            log_status_code = 400
            log_details = "Source PDF contains no pages to scan."
            raise HTTPException(status_code=400, detail=log_details)

        zip_buffer = io.BytesIO()

        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zipf:
            for i in range(doc.page_count):
                page = doc.load_page(i)
                pix = page.get_pixmap(dpi=150) 
                img_bytes = pix.tobytes(image_format.upper())
                zipf.writestr(f"{base_name}_page_{i + 1}.{image_format}", img_bytes)
        
        zip_buffer.seek(0)

        # SUCCESS PATH
        log_status_code = 200
        log_details = f"PDF scanned successfully to {doc.page_count} {image_format} images."
        
        return Response(
            content=zip_buffer.getvalue(),
            media_type="application/zip",
            headers={"Content-Disposition": f"attachment; filename={output_filename}"}
        )

    except HTTPException as e:
        raise e
            
    except Exception as e:
        log_details = f"Internal Server Error during scanning: {str(e)}"
        log_status_code = 500
        raise HTTPException(status_code=500, detail=log_details)
        
    finally:
        if doc and not doc.is_closed: doc.close()
        await save_to_mariadb(
            endpoint="/scan_pdf",
            status_code=log_status_code,
            filename_in=input_filename,
            filename_out=output_filename if log_status_code == 200 else None,
            details=log_details
        )


# --- PDF OCR Endpoint ---
@app.post("/ocr_pdf", summary="Convert Scanned PDF to Searchable Text (OCR)", tags=["PDF Manipulation"])
async def ocr_pdf_endpoint(
    source_pdf: UploadFile = File(..., description="The scanned PDF file to make searchable.")
):
    input_filename = source_pdf.filename
    output_filename = f"ocr_{input_filename}"
    log_status_code = 500
    log_details = "OCR operation initiated."
    doc = None
    output_doc = None

    try:
        pdf_bytes = await source_pdf.read()
        
        try:
            doc = fitz.open("pdf", pdf_bytes)
        except Exception as e:
            log_status_code = 400
            log_details = f"Invalid PDF file: {e}"
            raise HTTPException(status_code=400, detail=log_details)

        if doc.page_count == 0:
            log_status_code = 400
            log_details = "Source PDF contains no pages."
            raise HTTPException(status_code=400, detail=log_details)
            
        output_doc = fitz.open()

        for i, page in enumerate(doc):
            ocr_result_bytes = page.ocr_pdf(
                language="eng", 
                tesseract="tesseract", 
                layer=1
            )
            temp_ocr_doc = fitz.open("pdf", ocr_result_bytes)
            output_doc.insert_pdf(temp_ocr_doc)
            temp_ocr_doc.close()

        output_buffer = io.BytesIO(output_doc.tobytes())
        output_buffer.seek(0)

        # SUCCESS PATH
        log_status_code = 200
        log_details = "OCR completed successfully."
        
        return Response(
            content=output_buffer.getvalue(),
            media_type="application/pdf",
            headers={"Content-Disposition": f"attachment; filename={output_filename}"}
        )
        
    except HTTPException as e:
        raise e
            
    except Exception as e:
        log_details = f"OCR processing failed. Check Tesseract installation/PATH. Error: {str(e)}"
        log_status_code = 500
        raise HTTPException(status_code=500, detail=log_details)
        
    finally:
        if doc and not doc.is_closed: doc.close()
        if output_doc and not output_doc.is_closed: output_doc.close()
        await save_to_mariadb(
            endpoint="/ocr_pdf",
            status_code=log_status_code,
            filename_in=input_filename,
            filename_out=output_filename if log_status_code == 200 else None,
            details=log_details
        )

@app.post("/convert/excel-to-pdf/", tags=["Conversion Utility"])
async def convert_excel_to_pdf(
    excel_file: UploadFile = File(..., description="Excel file (.xlsx) to convert to PDF.")
):
    """
    Handles the conversion of an uploaded Excel file to PDF using subprocess 
    to call the LibreOffice 'soffice' command, and logs the operation to MariaDB.
    """
    # Initialize logging variables before the try block
    input_filename_original = excel_file.filename
    output_filename_final = None
    log_status_code = 500  # Default to internal error - THIS LINE IS NOW CLEAN
    log_details = "Conversion process started."

    # Read the uploaded file content once
    excel_content = await excel_file.read()
    
    # Create a temporary working directory for file operations
    with tempfile.TemporaryDirectory() as temp_dir:
        unique_id = str(uuid.uuid4())
        
        # Paths for input and expected output within the temp directory
        temp_input_filename = f"input_{unique_id}.xlsx"
        temp_output_filename = f"input_{unique_id}.pdf"
        
        input_path = os.path.join(temp_dir, temp_input_filename)
        output_path = os.path.join(temp_dir, temp_output_filename)
        
        try:
            # --- FILE SAVE ---
            with open(input_path, "wb") as f:
                f.write(excel_content)

            # --- CONVERSION COMMAND ---
            conversion_command = [
                'C:\\Program Files\\LibreOffice\\program\\soffice.exe',
                '--headless',            # Run without a graphical interface
                '--convert-to', 'pdf',   # Target format is PDF
                input_path,              # The input file
                '--outdir', temp_dir     # Place the output file in the temp directory
            ]
            
            # --- EXECUTE CONVERSION ---
            result = subprocess.run(
                conversion_command,
                capture_output=True,
                check=True,  
                text=True
            )
            
            # --- POST-CONVERSION CHECK ---
            if not os.path.exists(output_path):
                raise HTTPException(
                    status_code=500,
                    detail=f"Conversion failed. Output file not created. soffice output: {result.stderr.strip()}"
                )

            # --- SUCCESS PATH ---
            with open(output_path, "rb") as f:
                pdf_data = f.read()

            base_name = input_filename_original.rsplit('.', 1)[0]
            final_filename = f"{base_name}.pdf"
            
            # Update success log variables
            log_status_code = 200
            log_details = "Success"
            output_filename_final = final_filename

            return Response(
                content=pdf_data, 
                media_type='application/pdf',
                headers={"Content-Disposition": f"attachment; filename={final_filename}"}
            )
        
        except FileNotFoundError as e:
            log_details = f"Conversion tool (soffice) not found: {e}. Check SOFFICE_PATH."
            raise HTTPException(status_code=500, detail=log_details)

        except subprocess.CalledProcessError as e:
            log_details = f"LibreOffice conversion failed. Stderr: {e.stderr.strip()}"
            raise HTTPException(status_code=500, detail=log_details)
        
        except HTTPException as e:
            # Catch all explicit HTTP errors and pass them to be logged
            log_status_code = e.status_code
            log_details = e.detail
            raise e
            
        except Exception as e:
            # Catch all other unexpected errors
            log_details = f"An unexpected server error occurred: {str(e)}"
            log_status_code = 500
            raise HTTPException(status_code=500, detail=log_details)
        
        finally:
            # --- DATABASE LOGGING (Executes last, always) ---
            await save_to_mariadb(
                endpoint="/convert/excel-to-pdf/",
                status_code=log_status_code,
                filename_in=input_filename_original,
                filename_out=output_filename_final,
                details=log_details
            )

if __name__ == '__main__':
    # Running on port 8006
    uvicorn.run(app, host="127.0.0.1", port=8000)


def redact_pdf_content(input_pdf_bytes: bytes, terms_to_redact: List[str]) -> bytes:
    """
    [EXISTING FUNCTION] Performs text and area redaction.
    """
    try:
        pdf_doc = fitz.open(stream=input_pdf_bytes, filetype="pdf")
        
        for page_num in range(len(pdf_doc)):
            page = pdf_doc.load_page(page_num)
            
            if terms_to_redact:
                for term in terms_to_redact:
                    text_instances = page.search_for(term)
                    for rect in text_instances:
                        page.add_redact_annot(
                            rect, 
                            text="REDACTED", 
                            fill=(0, 0, 0)
                        )

            # Fixed area redaction remains as an example
            fixed_area_rect = fitz.Rect(50, 50, 200, 100)
            page.add_redact_annot(
                fixed_area_rect,
                text="FIXED AREA REDACTED",
                fill=(0.8, 0, 0)
            )
            
            page.apply_redactions()

        output_buffer = io.BytesIO()
        pdf_doc.save(output_buffer)
        pdf_doc.close()

        return output_buffer.getvalue()

    except Exception as e:
        print(f"Error during PDF redaction: {e}")
        raise HTTPException(status_code=500, detail=f"Failed to process PDF for redaction: {str(e)}")


def compare_pdfs_visually(pdf_a_bytes: bytes, pdf_b_bytes: bytes) -> List[Dict[str, Any]]:
    """
    [EXISTING FUNCTION] Compares two PDFs page-by-page.
    """
    try:
        doc_a = fitz.open(stream=pdf_a_bytes, filetype="pdf")
        doc_b = fitz.open(stream=pdf_b_bytes, filetype="pdf")

        num_pages_a = len(doc_a)
        num_pages_b = len(doc_b)

        if num_pages_a != num_pages_b:
            raise HTTPException(
                status_code=400,
                detail=f"Page count mismatch: File A has {num_pages_a} pages, File B has {num_pages_b} pages. Cannot compare documents of different lengths."
            )

        comparison_results = []
        DPI = 200 
        
        for i in range(num_pages_a):
            page_a = doc_a.load_page(i)
            pix_a = page_a.get_pixmap(dpi=DPI)
            img_a = Image.open(io.BytesIO(pix_a.tobytes(output="png"))).convert("RGB")

            page_b = doc_b.load_page(i)
            pix_b = page_b.get_pixmap(dpi=DPI)
            img_b = Image.open(io.BytesIO(pix_b.tobytes(output="png"))).convert("RGB")
            
            diff_img = ImageChops.difference(img_a, img_b)
            
            extrema = diff_img.getextrema()
            is_different = any(extrema[band][1] > 0 for band in range(len(extrema)))
            
            def image_to_base64(img: Image.Image) -> str:
                buffer = io.BytesIO()
                img.save(buffer, format="JPEG") 
                return base64.b64encode(buffer.getvalue()).decode('utf-8')
            
            b64_a = image_to_base64(img_a)
            b64_b = image_to_base64(img_b)
            b64_diff = image_to_base64(diff_img)
            
            comparison_results.append({
                "page_num": i + 1,
                "is_different": is_different,
                "image_a_b64": b64_a,
                "image_b_b64": b64_b,
                "diff_image_b64": b64_diff,
            })
            
        doc_a.close()
        doc_b.close()
        return comparison_results

    except HTTPException:
        raise
    except Exception as e:
        print(f"Error during PDF comparison: {e}")
        raise HTTPException(status_code=500, detail=f"Failed to process PDF comparison: {str(e)}")

def crop_pdf_content(input_pdf_bytes: bytes, left: float, top: float, right: float, bottom: float, page_num: Optional[int]) -> bytes:
    """
    Crops PDF document(s) by adjusting the crop box based on percentage margins.
    Margins are applied relative to the page dimensions.
    """
    try:
        pdf_doc = fitz.open(stream=input_pdf_bytes, filetype="pdf")
        
        # Determine which pages to process
        pages_to_process = []
        if page_num is not None:
            # Page number is 1-based, list is 0-based
            page_index = page_num - 1
            if 0 <= page_index < len(pdf_doc):
                pages_to_process.append(pdf_doc.load_page(page_index))
            else:
                raise ValueError("Invalid page number provided.")
        else:
            # Process all pages
            pages_to_process = [pdf_doc.load_page(i) for i in range(len(pdf_doc))]

        for page in pages_to_process:
            # Get the existing crop box (or media box if no crop box set)
            rect = page.rect
            width = rect.width
            height = rect.height
            
            # 1. Calculate the margin widths in points based on input percentages
            left_margin_pts = width * (left / 100.0)
            top_margin_pts = height * (top / 100.0)
            right_margin_pts = width * (right / 100.0)
            bottom_margin_pts = height * (bottom / 100.0)

            # 2. Calculate new crop box coordinates
            new_x0 = rect.x0 + left_margin_pts
            new_y0 = rect.y0 + top_margin_pts
            new_x1 = rect.x1 - right_margin_pts
            new_y1 = rect.y1 - bottom_margin_pts

            # 3. Create the new crop rectangle and apply it
            new_rect = fitz.Rect(new_x0, new_y0, new_x1, new_y1)

            # Safety check: ensure the new box is valid
            if new_rect.x0 >= new_rect.x1 or new_rect.y0 >= new_rect.y1:
                 raise ValueError("Crop box is inverted or zero-sized. Margins are too large.")
            
            # Setting the crop box permanently crops the visible area of the page
            page.set_cropbox(new_rect)
            
        # Save the modified document to an in-memory buffer
        output_buffer = io.BytesIO()
        pdf_doc.save(output_buffer)
        pdf_doc.close()

        return output_buffer.getvalue()

    except ValueError as e:
        # Catch explicit value errors (like invalid page number or oversized margins)
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        print(f"Error during PDF cropping: {e}")
        raise HTTPException(status_code=500, detail=f"Failed to process PDF for cropping: {str(e)}")


# ----------------------------------------------------------------------
# API ENDPOINTS (MODIFIED FOR LOGGING)
# ----------------------------------------------------------------------

@app.post("/redact-pdf", summary="Redact sensitive data from an uploaded PDF")
async def redact_pdf(
    file: UploadFile = File(..., description="The PDF file to redact."),
    terms: str = Form(..., description="Comma-separated list of text terms to redact (e.g., 'SSN,Address,Secret').")
):
    """
    Accepts a PDF file and a list of specific text strings to find and permanently redact.
    """
    input_filename = file.filename
    output_filename = f"redacted_{file.filename}"
    log_status_code = 500
    log_details = "Redaction initiated."

    try:
        if file.content_type != "application/pdf":
            log_status_code = 400
            log_details = "Invalid file type. Only PDF files are accepted."
            raise HTTPException(status_code=400, detail=log_details)

        terms_list = [term.strip() for term in terms.split(',') if term.strip()]
        
        if not terms_list:
            log_status_code = 400
            log_details = "Redaction terms cannot be empty."
            raise HTTPException(status_code=400, detail=log_details)
        
        pdf_bytes = await file.read()
        redacted_pdf_bytes = redact_pdf_content(pdf_bytes, terms_list)
        
        # SUCCESS PATH
        log_status_code = 200
        log_details = f"Redaction successful. Terms: {terms_list}"
        
        return Response(
            content=redacted_pdf_bytes,
            media_type="application/pdf",
            headers={"Content-Disposition": f"attachment; filename={output_filename}"}
        )

    except HTTPException as e:
        # Catch all explicit HTTP errors and log the failure
        log_status_code = e.status_code
        log_details = e.detail
        raise e
            
    except Exception as e:
        # Catch all other unexpected errors
        log_details = f"Internal Server Error during redaction: {str(e)}"
        log_status_code = 500
        raise HTTPException(status_code=500, detail=log_details)
        
    finally:
        # --- DATABASE LOGGING ---
        await save_to_mariadb(
            endpoint="/redact-pdf",
            status_code=log_status_code,
            filename_in=input_filename,
            filename_out=output_filename if log_status_code == 200 else None,
            details=log_details
        )


@app.post("/compare-pdfs", summary="Visually compare two PDF versions side-by-side")
async def compare_pdfs(
    file_a: UploadFile = File(..., description="PDF File A (Old Version)"),
    file_b: UploadFile = File(..., description="PDF File B (New Version)")
):
    """
    Compares two PDF files visually, page by page.
    """
    filename_a = file_a.filename
    filename_b = file_b.filename
    log_status_code = 500
    log_details = "Comparison initiated."
    
    try:
        if file_a.content_type != "application/pdf" or file_b.content_type != "application/pdf":
            log_status_code = 400
            log_details = "Invalid file type. Both uploads must be PDF files."
            raise HTTPException(status_code=400, detail=log_details)
        
        pdf_a_bytes = await file_a.read()
        pdf_b_bytes = await file_b.read()
        
        comparison_data = compare_pdfs_visually(pdf_a_bytes, pdf_b_bytes)
        
        # SUCCESS PATH
        log_status_code = 200
        log_details = "Comparison successful."

        return JSONResponse(
            content={
                "filename_a": filename_a,
                "filename_b": filename_b,
                "results": comparison_data,
                "message": log_details
            }
        )

    except HTTPException as e:
        log_status_code = e.status_code
        log_details = e.detail
        raise e
            
    except Exception as e:
        log_details = f"Internal Server Error during comparison: {str(e)}"
        log_status_code = 500
        raise HTTPException(status_code=500, detail=log_details)
        
    finally:
        # --- DATABASE LOGGING ---
        # Note: Comparison has two input files and no output file
        log_input = f"{filename_a} | {filename_b}"
        await save_to_mariadb(
            endpoint="/compare-pdfs",
            status_code=log_status_code,
            filename_in=log_input,
            filename_out=None,
            details=log_details
        )


@app.post("/crop-pdf", summary="Crop margins from PDF document(s) by percentage")
async def crop_pdf(
    file: UploadFile = File(..., description="The PDF file to crop."),
    left_margin_pc: float = Form(0.0, ge=0.0, description="Left margin to remove (0-100%)."),
    top_margin_pc: float = Form(0.0, ge=0.0, description="Top margin to remove (0-100%)."),
    right_margin_pc: float = Form(0.0, ge=0.0, description="Right margin to remove (0-100%)."),
    bottom_margin_pc: float = Form(0.0, ge=0.0, description="Bottom margin to remove (0-100%)."),
    page_number: Optional[int] = Form(None, ge=1, description="Optional: Specify page number (1-based) to crop. Leave blank for all pages.")
):
    """
    Crops the PDF document by setting a new crop box based on margin percentages.
    """
    input_filename = file.filename
    output_filename = f"cropped_{file.filename}"
    log_status_code = 500
    log_details = "Cropping initiated."
    
    try:
        if file.content_type != "application/pdf":
            log_status_code = 400
            log_details = "Invalid file type. Only PDF files are accepted."
            raise HTTPException(status_code=400, detail=log_details)
        
        # Check that at least one margin is non-zero
        if left_margin_pc + top_margin_pc + right_margin_pc + bottom_margin_pc == 0.0:
            log_status_code = 400
            log_details = "At least one margin percentage must be greater than 0 to perform cropping."
            raise HTTPException(status_code=400, detail=log_details)
            
        pdf_bytes = await file.read()
        
        cropped_pdf_bytes = crop_pdf_content(
            pdf_bytes, 
            left_margin_pc, 
            top_margin_pc, 
            right_margin_pc, 
            bottom_margin_pc, 
            page_number
        )
        
        # SUCCESS PATH
        log_status_code = 200
        log_details = f"Cropping successful. Margins: L{left_margin_pc}, T{top_margin_pc}, R{right_margin_pc}, B{bottom_margin_pc}. Page: {page_number or 'All'}"

        return Response(
            content=cropped_pdf_bytes,
            media_type="application/pdf",
            headers={"Content-Disposition": f"attachment; filename={output_filename}"}
        )

    except HTTPException as e:
        log_status_code = e.status_code
        log_details = e.detail
        raise e
            
    except Exception as e:
        log_details = f"Internal Server Error during cropping: {str(e)}"
        log_status_code = 500
        raise HTTPException(status_code=500, detail=log_details)
        
    finally:
        # --- DATABASE LOGGING ---
        await save_to_mariadb(
            endpoint="/crop-pdf",
            status_code=log_status_code,
            filename_in=input_filename,
            filename_out=output_filename if log_status_code == 200 else None,
            details=log_details
        )


@app.get("/", include_in_schema=False)
def read_root():
    """Simple root endpoint to direct users to the documentation."""
    return JSONResponse(
        content={"message": "Welcome to the PDF Utility Service. Go to /docs for API documentation."}
    )


class WatermarkRequest(BaseModel):
    pass

# --- Core PDF Logic (Synchronous) ---

def apply_watermark_to_pdf(source_bytes: bytes, watermark_bytes: bytes) -> bytes:
    """Underlays the watermark PDF beneath every page of the source PDF."""
    
    try:
        source_reader = PdfReader(io.BytesIO(source_bytes))
        watermark_reader = PdfReader(io.BytesIO(watermark_bytes))
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Error reading PDF files: {e}")

    if len(source_reader.pages) == 0:
        raise HTTPException(status_code=400, detail="Source PDF contains no pages.")
    
    if len(watermark_reader.pages) == 0:
        raise HTTPException(status_code=400, detail="Watermark PDF contains no pages.")

    watermark_page = watermark_reader.pages[0]
    writer = PdfWriter()

    for page_num in range(len(source_reader.pages)):
        source_page = source_reader.pages[page_num]
        
        # Clone the watermark page to serve as the base layer
        output_page = watermark_page.clone(pdf_dest=writer)
        
        # Merge the original source content on TOP of the watermark
        output_page.merge_page(source_page)
        
        writer.add_page(output_page)

    output_buffer = io.BytesIO()
    writer.write(output_buffer)
    output_buffer.seek(0)
    
    return output_buffer.getvalue()


def rotate_pdf(source_bytes: bytes, angle: int) -> bytes:
    """Rotates all pages of a PDF by the specified angle (90, 180, or 270 degrees)."""
    if angle not in [90, 180, 270]:
        raise HTTPException(status_code=400, detail="Rotation angle must be 90, 180, or 270 degrees.")

    try:
        reader = PdfReader(io.BytesIO(source_bytes))
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Error reading PDF file: {e}")

    writer = PdfWriter()
    
    for page in reader.pages:
        page.rotate(angle)
        writer.add_page(page)

    output_buffer = io.BytesIO()
    writer.write(output_buffer)
    output_buffer.seek(0)
    
    return output_buffer.getvalue()

def roman_to_int(roman: str) -> int:
    """Converts a Roman numeral string to an integer."""
    roman = roman.upper()
    roman_map = {'I': 1, 'V': 5, 'X': 10, 'L': 50, 'C': 100, 'D': 500, 'M': 1000}
    int_val = 0
    prev_val = 0
    
    for char in reversed(roman):
        val = roman_map.get(char, 0)
        if val < prev_val:
            int_val -= val
        else:
            int_val += val
        prev_val = val
        
    if int_val == 0 and roman != "":
        raise ValueError("Invalid Roman numeral character.")
        
    return int_val

def parse_page_range(page_string: str) -> set[int]:
    """Parses a string like '1,3,5-7' or 'i,iii,v-vii' into a set of 0-indexed physical page numbers."""
    page_indices = set()
    parts = page_string.replace(' ', '').split(',')
    
    def part_to_1_indexed_int(p: str) -> int:
        try:
            num = int(p)
            if num < 1: raise ValueError("Page number must be 1 or greater.")
            return num
        except ValueError:
            try:
                num = roman_to_int(p)
                if num < 1: raise ValueError("Roman numeral represents a number less than 1.")
                return num
            except ValueError:
                raise ValueError(f"'{p}' is not a valid Arabic or Roman numeral.")
    
    for part in parts:
        if not part: continue
        
        if '-' in part:
            try:
                start_part, end_part = part.split('-')
                start = part_to_1_indexed_int(start_part)
                end = part_to_1_indexed_int(end_part)

                if start > end: raise ValueError("Start page in range must be less than or equal to end page.")
                    
                for i in range(start - 1, end): page_indices.add(i)
            except ValueError as e:
                raise ValueError(f"Invalid page range: {e}")
        else:
            try:
                page_num = part_to_1_indexed_int(part)
                page_indices.add(page_num - 1)
            except ValueError as e:
                raise ValueError(f"Invalid page number: {e}")
    
    return page_indices

# --- FastAPI Endpoints (with Logging) ---

## PDF Watermark Endpoint

@app.post("/watermark", tags=["PDF Processing"])
async def watermark_pdf(
    source_pdf: UploadFile = File(..., description="The main PDF file to be watermarked."),
    watermark_file: UploadFile = File(..., description="A small PDF file containing the watermark content.")
):
    input_filename = source_pdf.filename
    watermark_filename = watermark_file.filename
    output_filename = f"watermarked_{input_filename}"
    log_status_code = 500
    log_details = "Operation initiated."
    
    try:
        # Read the file contents asynchronously
        source_bytes = await source_pdf.read()
        watermark_bytes = await watermark_file.read()

        # Apply the watermarking logic (runs in FastAPI's threadpool automatically)
        watermarked_bytes = apply_watermark_to_pdf(source_bytes, watermark_bytes)
        
        # SUCCESS PATH
        log_status_code = 200
        log_details = "PDF watermarked successfully."

        # Return the new PDF file
        return Response(
            content=watermarked_bytes,
            media_type="application/pdf",
            headers={
                "Content-Disposition": f"attachment; filename={output_filename}"
            }
        )

    except HTTPException as e:
        log_status_code = e.status_code
        log_details = e.detail
        raise e
    except Exception as e:
        log_details = f"An unexpected error occurred during PDF watermarking: {e}"
        raise HTTPException(status_code=500, detail=log_details)
    finally:
        await save_to_mariadb(
            endpoint="/watermark",
            status_code=log_status_code,
            # Log both input files
            filename_in=f"{input_filename} | Watermark: {watermark_filename}",
            filename_out=output_filename if log_status_code == 200 else None,
            details=log_details
        )

## PDF Rotate Endpoint

@app.post("/rotate", tags=["PDF Processing"])
async def rotate_pdf_endpoint(
    source_pdf: UploadFile = File(..., description="The PDF file to be rotated."),
    angle: int = Query(90, description="The rotation angle in degrees (must be 90, 180, or 270).")
):
    input_filename = source_pdf.filename
    output_filename = f"rotated_{angle}_{input_filename}"
    log_status_code = 500
    log_details = "Operation initiated."
    
    try:
        if angle not in [90, 180, 270]:
            log_status_code = 400
            log_details = "Rotation angle must be 90, 180, or 270 degrees."
            raise HTTPException(status_code=400, detail=log_details)

        source_bytes = await source_pdf.read()

        # Apply the rotation logic (runs in FastAPI's threadpool automatically)
        rotated_bytes = rotate_pdf(source_bytes, angle)

        # SUCCESS PATH
        log_status_code = 200
        log_details = f"PDF rotated by {angle} degrees successfully."

        # Return the new PDF file
        return Response(
            content=rotated_bytes,
            media_type="application/pdf",
            headers={
                "Content-Disposition": f"attachment; filename={output_filename}"
            }
        )

    except HTTPException as e:
        log_status_code = e.status_code
        log_details = e.detail
        raise e
    except Exception as e:
        log_details = f"An unexpected error occurred during PDF rotation: {e}"
        raise HTTPException(status_code=500, detail=log_details)
    finally:
        await save_to_mariadb(
            endpoint="/rotate",
            status_code=log_status_code,
            filename_in=input_filename,
            filename_out=output_filename if log_status_code == 200 else None,
            details=log_details
        )

## JPG to PDF Conversion Endpoint

@app.post("/convert/jpg-to-pdf/", tags=["Conversion Utility"])
async def convert_jpg_to_pdf(
    image_files: List[UploadFile] = File(..., description="One or more JPG files to convert and merge into a PDF.")
):
    if not image_files:
        raise HTTPException(status_code=400, detail="No image files were provided for conversion.")

    input_filenames = ", ".join([f.filename for f in image_files])
    first_file_name = image_files[0].filename.rsplit('.', 1)[0] if image_files[0].filename else "images"
    output_filename = f"{first_file_name}_merged.pdf"
    log_status_code = 500
    log_details = "Operation initiated."

    pdf_buffer = io.BytesIO()
    pdf_document = None
    
    try:
        pdf_document = fitz.open()

        for image_file in image_files:
            if not image_file.content_type in ["image/jpeg", "image/jpg"]:
                log_status_code = 400
                log_details = f"File '{image_file.filename}' is not a JPEG image. Only JPG/JPEG files are supported."
                raise HTTPException(status_code=400, detail=log_details)

            image_bytes = await image_file.read()
            
            # Use PyMuPDF to get image dimensions and create a page
            with fitz.open(stream=image_bytes, filetype="jpeg") as img_doc:
                img_page = img_doc[0]
                rect = img_page.rect
                new_page = pdf_document.new_page(width=rect.width, height=rect.height)
                new_page.insert_image(rect, stream=image_bytes)

        pdf_document.save(pdf_buffer)
        pdf_buffer.seek(0)
        
        # SUCCESS PATH
        log_status_code = 200
        log_details = f"Converted and merged {len(image_files)} JPG files into PDF successfully."

        return Response(
            content=pdf_buffer.read(), 
            media_type='application/pdf',
            headers={"Content-Disposition": f"attachment; filename={output_filename}"}
        )

    except HTTPException as e:
        log_status_code = e.status_code
        log_details = e.detail
        raise e
    except Exception as e:
        log_details = f"An error occurred during JPG to PDF conversion: {e}"
        raise HTTPException(status_code=500, detail=log_details)
    finally:
        if pdf_document and not pdf_document.is_closed: pdf_document.close()
        await save_to_mariadb(
            endpoint="/convert/jpg-to-pdf/",
            status_code=log_status_code,
            filename_in=input_filenames,
            filename_out=output_filename if log_status_code == 200 else None,
            details=log_details
        )

## DOCX/DOC to PDF Conversion Endpoint

SOFFICE_PATH = r"C:\Program Files\LibreOffice\program\soffice.exe"

@app.post("/convert/", tags=["Conversion"])
async def convert_doc_to_pdf(doc_file: UploadFile = File(...)):
    input_filename = doc_file.filename
    output_filename_base = os.path.splitext(input_filename)[0] + ".pdf"
    log_status_code = 500
    log_details = "Operation initiated."
    
    # Check if the configured soffice path exists before attempting conversion
    if not os.path.exists(SOFFICE_PATH):
        log_details = f"SOFFICE executable not found. Path: {SOFFICE_PATH}"
        raise HTTPException(status_code=500, detail=log_details)
    
    try:
        # 1. Create a secure, unique temporary directory for this request
        with tempfile.TemporaryDirectory() as temp_dir:
            
            unique_id = str(uuid.uuid4())
            file_suffix = os.path.splitext(doc_file.filename)[-1] if doc_file.filename else ".docx"
            input_filename_temp = f"input_{unique_id}{file_suffix}"
            
            input_filepath = os.path.join(temp_dir, input_filename_temp)
            output_filepath = os.path.join(temp_dir, os.path.splitext(input_filename_temp)[0] + ".pdf")

            # 2. Save the uploaded file to the temporary directory
            with open(input_filepath, "wb") as f_out:
                shutil.copyfileobj(doc_file.file, f_out)

            # 3. Convert the file to PDF using LibreOffice (soffice)
            conversion_command = [
                SOFFICE_PATH, 
                '--headless', 
                '--convert-to', 
                'pdf', 
                input_filepath, 
                '--outdir', 
                temp_dir
            ]
            
            # Execute the command (runs in FastAPI's threadpool automatically)
            result = subprocess.run(
                conversion_command, 
                capture_output=True, 
                text=True, 
                check=True
            )
            
            # 4. Check if the PDF file exists after conversion
            if not os.path.exists(output_filepath):
                log_details = f"PDF conversion failed silently. Soffice Output: {result.stdout}, Stderr: {result.stderr}"
                raise HTTPException(status_code=500, detail=log_details)

            # 5. Read the generated PDF into memory
            with open(output_filepath, 'rb') as f_pdf:
                pdf_content = f_pdf.read()

            # SUCCESS PATH
            log_status_code = 200
            log_details = "Document to PDF conversion successful."
            
            # 6. Return the PDF content as a response
            return Response(
                content=pdf_content, 
                media_type='application/pdf',
                headers={"Content-Disposition": f"attachment; filename={output_filename_base}"}
            )

    except subprocess.CalledProcessError as e:
        log_details = f"Conversion process failed. Soffice returned an error. Stderr: {e.stderr}"
        log_status_code = 500
        raise HTTPException(status_code=500, detail=log_details)
    except HTTPException as e:
        log_status_code = e.status_code
        log_details = e.detail
        raise e
    except Exception as e:
        log_details = f"An unexpected error occurred: {e}"
        log_status_code = 500
        raise HTTPException(status_code=500, detail=log_details)
    finally:
        await save_to_mariadb(
            endpoint="/convert/",
            status_code=log_status_code,
            filename_in=input_filename,
            filename_out=output_filename_base if log_status_code == 200 else None,
            details=log_details
        )


## PDF Split Endpoint

@app.post("/split/", tags=["PDF Utility"])
async def split_pdf(
    pdf_file: UploadFile = File(..., description="The PDF file to split"),
    pages: str = Form(..., description="Comma-separated list of 1-indexed page numbers/ranges (e.g., '1,3,5-7' or 'i,iii,v-vii')")
):
    input_filename = pdf_file.filename
    base_name = input_filename.rsplit('.', 1)[0]
    output_filename = f"{base_name}_split.pdf"
    log_status_code = 500
    log_details = "Operation initiated."

    try:
        # 1. Parse the desired page range
        desired_page_indices = parse_page_range(pages)

        # 2. Read the uploaded PDF file content into a memory stream
        pdf_content = await pdf_file.read()
        pdf_stream = io.BytesIO(pdf_content)

        # 3. Initialize PDF reader and writer
        reader = PdfReader(pdf_stream)
        writer = PdfWriter()
        total_pages = len(reader.pages)
        
        if not desired_page_indices:
             raise HTTPException(status_code=400, detail="No valid pages were specified for splitting.")

        # 4. Iterate over desired pages and add them to the writer
        for index in sorted(desired_page_indices):
            if index >= total_pages:
                log_status_code = 400
                log_details = f"Requested page {index + 1} (physical page) is out of bounds. PDF has {total_pages} pages."
                raise HTTPException(status_code=400, detail=log_details)
            
            writer.add_page(reader.pages[index])

        # 5. Write the new PDF content to an output memory stream
        output_stream = io.BytesIO()
        writer.write(output_stream)
        output_stream.seek(0)
        
        # SUCCESS PATH
        log_status_code = 200
        log_details = f"PDF split successfully. Extracted {len(desired_page_indices)} pages from the range: {pages}."

        # 6. Return the new PDF content
        return Response(
            content=output_stream.read(), 
            media_type='application/pdf',
            headers={"Content-Disposition": f"attachment; filename={output_filename}"}
        )

    except ValueError as e:
        log_status_code = 400
        log_details = f"Invalid page format: {e}"
        raise HTTPException(status_code=400, detail=log_details)
    except HTTPException as e:
        log_status_code = e.status_code
        log_details = e.detail
        raise e
    except Exception as e:
        log_details = f"An error occurred while splitting the PDF: {e}"
        raise HTTPException(status_code=500, detail=log_details)
    finally:
        await save_to_mariadb(
            endpoint="/split/",
            status_code=log_status_code,
            filename_in=input_filename,
            filename_out=output_filename if log_status_code == 200 else None,
            details=f"Pages: {pages}. {log_details}"
        )


# --- Run Instructions ---
if __name__ == "__main__":
    uvicorn.run(app, host="127.0.0.1", port=8000)


@app.post(
    "/merge-pdfs/",
    summary="Merge multiple PDFs",
    response_description="The resulting merged PDF file",
)
async def merge_pdfs(
    files: list[UploadFile] = File(
        ...,
        description="A list of PDF files to be merged, uploaded in the desired order."
    )
):
    """
    Merges a list of uploaded PDF files into a single, cohesive PDF document.
    Files must be valid PDF documents.
    """
    # Note: DB connection logic can be integrated here if you need to log metadata
    # about the merge operation or user information.
    
    if len(files) < 2:
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail="Please upload at least two PDF files to merge."
        )

    # Initialize the PdfWriter for the output document
    pdf_writer = PdfWriter() 
    valid_pdfs_processed = 0

    try:
        # Iterate through the list of uploaded files
        for upload_file in files:
            file_name = upload_file.filename
            
            # Read the file content into an in-memory buffer
            pdf_bytes = await upload_file.read()
            pdf_buffer = io.BytesIO(pdf_bytes)
            pdf_buffer.seek(0) # Ensure buffer is at the start for PdfReader

            try:
                # Attempt to read the PDF content using pypdf
                pdf_reader = PdfReader(pdf_buffer)
                
                # Check if the PDF has pages (simple validation)
                if len(pdf_reader.pages) > 0:
                    # Append all pages from the current reader to the writer
                    pdf_writer.append_pages_from_reader(pdf_reader)
                    logging.info(f"Successfully appended file: {file_name}")
                    valid_pdfs_processed += 1
                else:
                    logging.warning(f"File {file_name} is empty and was skipped.")

            except Exception as e:
                # Catch any errors during PDF reading (e.g., file is corrupted or not a PDF)
                logging.error(f"Error processing file {file_name}: {e}")
                
                # Raise a specific error for better user feedback.
                raise HTTPException(
                    status_code=status.HTTP_422_UNPROCESSABLE_ENTITY,
                    detail=f"File '{file_name}' is either not a valid PDF or is corrupted."
                ) from e

        if valid_pdfs_processed == 0:
            raise HTTPException(
                status_code=status.HTTP_400_BAD_REQUEST,
                detail="No valid PDF files were successfully processed."
            )
            
        # Write the merged PDF to an output buffer
        output_buffer = io.BytesIO()
        pdf_writer.write(output_buffer)
        
        # Reset buffer position to the start before returning
        output_buffer.seek(0)
        
        # Return the merged PDF bytes as a Response
        return Response(
            content=output_buffer.read(),
            media_type="application/pdf",
            headers={
                "Content-Disposition": "attachment; filename=merged_document.pdf"
            }
        )

    except HTTPException:
        # Re-raise already constructed HTTP exceptions
        raise
    except Exception as e:
        # Handle unexpected server errors
        logging.error(f"An unexpected server error occurred during merging: {e}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail="An unexpected error occurred during the PDF merging process."
        )
if __name__ == "__main__":
    uvicorn.run(app, host="127.0.0.1", port=8000)