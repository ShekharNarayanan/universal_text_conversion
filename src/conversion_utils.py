"""
Conversion utilities script. Contains functions concerning conversion of file formats.

"""

import os
import subprocess
import time
from docx import (
    Document as docx_Document,
)  
from docx import Document as docx_Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from pypdf import PdfWriter, PdfReader
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter
import io, os
import sys

from tqdm import tqdm

# from spire.doc.common import FileFormat
from src.data_utils import output_data_path


# MOST COMMON LibreOffice install path (replace with your own path if different)
DEFAULT_SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.exe"


def convert_file_with_soffice(
    input_path: str,
    output_path: str,
    convert_to_format: str,
    soffice: str = DEFAULT_SOFFICE,
):
    """Convert file using LibreOffice's soffice command line tool.

    Args:
        input_path (str): path to input file
        output_path (str): path to output file
        convert_to_format (str): format to convert to (e.g., "docx", "pdf")
        soffice (str, optional): Path for soffice on PC. Defaults to DEFAULT_SOFFICE.
    """
    # extract output dir from output_path
    output_dir = os.path.dirname(output_path)
    try:
        subprocess.run(
            [
                soffice,
                "--headless",
                "--convert-to",
                convert_to_format,
                str(input_path),
                "--outdir",
                str(output_dir),
            ],
            check=True,
        )
    except FileNotFoundError:
        print("***********************************************************************")
        print("You do not have LibreOffice installed. Please install it and try again.")
        print("************************************************************************")
        print("")
        sys.exit()


def wait_for_file_release(path, timeout=5):
    """
    Wait for libreoffice to release file after processing
    """
    start = time.time()
    while time.time() - start < timeout:
        try:
            with open(path, "rb"):
                return True
        except PermissionError:
            time.sleep(0.1)
    raise PermissionError(f"File is locked too long: {path}")


def _add_title_to_docx(temp_docx_path: str, file_index):
    """
    Add title to the docx file. Title is a combination of file name and file index.
    Args:
        temp_docx_path (str): path of the temp docx file
        file_index (int): index of the file being processed
    """
    # title text
    suffix = os.path.splitext(os.path.basename(temp_docx_path))[0]
    suffix = suffix.split("_temp")[0]
    title_text = f"{file_index + 1}_{suffix}"

    doc = docx_Document(temp_docx_path)

    # Create the new paragraph element
    p = doc.add_paragraph()  # temp paragraph
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    run = p.add_run(title_text)
    run.bold = True
    run.font.size = Pt(16)

    # Move the XML of this paragraph to the top of the document
    body = doc._element.body
    body.insert(0, p._element)  # insert title at the top

    doc.save(temp_docx_path)



def _add_title_to_pdf(pdf_path: str, file_index: int):
    """
    Add title at the top of the first page.
    Returns: <original>_temp.pdf (same as before)
    """

    # title text consistent with your DOCX logic
    suffix = os.path.splitext(os.path.basename(pdf_path))[0].split("_temp")[0]
    title_text = f"{file_index + 1}_{suffix}"

    # create overlay PDF with title 
    packet = io.BytesIO()
    can = canvas.Canvas(packet, pagesize=letter)
    can.drawString(40, 760, title_text)   # top-left-ish, standard A4/Letter
    can.save()
    packet.seek(0)

    overlay_pdf = PdfReader(packet)
    base_pdf = PdfReader(pdf_path)
    writer = PdfWriter()

    # merge overlay onto first page
    first_page = base_pdf.pages[0]
    first_page.merge_page(overlay_pdf.pages[0])
    writer.add_page(first_page)

    # add remaining pages unchanged 
    for p in base_pdf.pages[1:]:
        writer.add_page(p)

    # save result to temp file
    temp_pdf = pdf_path.replace(".pdf", "_temp.pdf")
    with open(temp_pdf, "wb") as f:
        writer.write(f)

    return temp_pdf


def _rtf_to_docx(rtf_files: str):
    """Converts rtf files to docx

    Args:
        rtf_files (str): paths of rtf files
    Returns:
        converted_docx_path (str): path of the converted docx file
    """
    if not rtf_files:
        return
    else:
        for _, rtf_file in enumerate(
            tqdm(
                rtf_files,
                total=len(rtf_files),
                desc="Converting all rtf files into docx",
            )
        ):
            # get output path for converted docx
            converted_docx_path = os.path.splitext(rtf_file)[0] + ".docx"

            # Save the RTF file to a DOCX file
            convert_file_with_soffice(
                input_path=rtf_file,
                output_path=converted_docx_path,
                convert_to_format="docx",
            )
            print(converted_docx_path)
            os.remove(rtf_file)  # remove original rtf file after conversion

        return converted_docx_path


def _odts_to_docx(odt_files: str):
    """Converts odt files to docx

    Args:
        odt_files (str): paths of odt files

    Returns:
        converted_docx_path (str): path of the converted docx file
    """
    if not odt_files:
        return
    else:
        for _, odt_file in enumerate(
            tqdm(
                odt_files,
                total=len(odt_files),
                desc="Converting all odt files into docx",
            )
        ):
            # get output path for converted docx
            converted_docx_path = os.path.splitext(odt_file)[0] + ".docx"

            # convert to docx
            convert_file_with_soffice(
                input_path=odt_file,
                output_path=converted_docx_path,
                convert_to_format="docx",
            )

            os.remove(odt_file)  # remove original odt file after conversion
        return converted_docx_path


def _old_docs_to_docx(old_doc_files: str):
    """ "
    Convert old doc files to docx
    Args:
        old_doc_files (str): paths of old doc files
    Returns:
        converted_docx_path (str): path of the converted docx file
    """
    if not old_doc_files:
        return
    else:
        for _, old_doc_file in enumerate(
            tqdm(
                old_doc_files,
                total=len(old_doc_files),
                desc="Converting all old_doc_files into docx",
            )
        ):
            # get output path for converted docx
            converted_docx_path = os.path.splitext(old_doc_file)[0] + ".docx"

            # convert to docx
            convert_file_with_soffice(
                input_path=old_doc_file,
                output_path=converted_docx_path,
                convert_to_format="docx",
            )

            os.remove(old_doc_file)  # remove original old doc file after conversion
        return converted_docx_path


def _txt_to_docx(txt_files: str):
    """Converts txt files to docx

    Args:
        txt_files (str): paths of txt files
    """
    if not txt_files:
        return
    else:
        for _, txt_file in enumerate(
            tqdm(
                txt_files,
                total=len(txt_files),
                desc="convert txt files to docx",
            )
        ):
            # get output path for converted docx
            converted_docx_path = os.path.splitext(txt_file)[0] + ".docx"

            # save converted docx file
            convert_file_with_soffice(
                input_path=txt_file,
                output_path=converted_docx_path,
                convert_to_format="docx",
            )

            os.remove(txt_file)  # remove original txt file after conversion


def convert_evertything_to_docx(
    old_doc_files: str, txt_files: str, rtf_files: str, odt_files: str
):
    print("Converting all files to docx format...")
    # Convert everything to docx
    print("TOTAL OLD_DOC FILES:", len(old_doc_files))
    if len(old_doc_files) > 0:
        # save all converted docx files
        _old_docs_to_docx(old_doc_files)

    print("TOTAL ODT FILES:", len(odt_files))
    if len(odt_files) > 0:
        # save all converted docx files
        _odts_to_docx(odt_files)

    print("TOTAL RTF FILES:", len(rtf_files))
    if len(rtf_files) > 0:
        # save all converted docx files
        _rtf_to_docx(rtf_files)

    print("TOTAL TXT FILES:", len(txt_files))
    if len(txt_files) > 0:
        _txt_to_docx(txt_files)


def combine_files_as_pdf(
    files: str,
    parent_folder_path: str,
    output_file_name="COMBINED_TEXT_FILE",
):
    """Merge all text files of different file formats

    Args:
        docx_files(str), old_doc_files (str),pdf_files (str), txt_files (str): paths of text files based on their file formats
        parent_folder_path (str): path of the folder containing all the text files
        output_file_name (str, optional): name of the output file. Defaults to "COMBINED_TEXT_FILE".
    """
    # retrieve output directory
    output_folder_name = os.path.basename(parent_folder_path)
    output_dir = os.path.join(output_data_path, output_folder_name)

    # initialize pdf file that will contain all merged contents
    merged_pdf = PdfWriter()

    # Add text to the empty docx
    print("-" * 100)
    print(f"TOTAL DOCX FILES TO MERGE INTO PDFS {len(files)}")

    for i, file in enumerate(files):

        # check file format and add title accordingly
        if file.lower().endswith(".docx"):
            # add titles to each file being merged
            _add_title_to_docx(file, file_index=i)

            # convert docx to pdf and merge with merged_pdf variable
            temp_pdf_path = _docx_to_pdf(file)

        elif file.lower().endswith(".pdf"):
            temp_pdf_path = _add_title_to_pdf(pdf_path=file, file_index=i)
            

        # wait for file to be released
        wait_for_file_release(temp_pdf_path)
        
        merged_pdf.append(temp_pdf_path)
        os.remove(temp_pdf_path)  # remove temp pdf after merging


    # save merged pdf file
    output_pdf_path = os.path.join(output_dir, f"{output_file_name}.pdf")
    merged_pdf.write(output_pdf_path)
    merged_pdf.close()
    print(f"✔ Done: merged PDF saved to {output_pdf_path}")

    # Check page count and split if large
    try:
        split_pdf = _finalize_pdf(output_pdf_path)
        if split_pdf:
            os.remove(output_pdf_path)  # remove original large pdf if split was done
    except Exception as e:
        print(f"Error finalizing PDF: {e}. Proceeding without splitting.")


def _docx_to_pdf(docx_path: str):
    """
    Convert docx to pdf file

    Args:
        docx_path (str): path of docx file

    Returns:
        str: path of converted pdf file
    """
    pdf_path = docx_path.replace(".docx", ".pdf")
    # convert to pdf
    convert_file_with_soffice(
        input_path=docx_path, output_path=pdf_path, convert_to_format="pdf"
    )
    return pdf_path


def _get_pdf_page_count(pdf_path: str):
    """Get page count of pdf

    Args:
        pdf_path (str): the path of the pdf

    Returns:
        int: page count
    """
    reader = PdfReader(pdf_path)
    return len(reader.pages)


def _split_pdf_by_page_count(input_pdf_path: str, pages_per_file: int):
    """
    Splits a pdf with pages over the threshold limit into multiple pdf files. Used after all the merging is done. Used in _finalize_pdf()
    Rationale: Very large pdfs can be hard to parse, so breaking them down into smaller files is efficient.

    Args:
        input_pdf_path (str): the path of the pdf that is to be split
        pages_per_file (int): number of pages contained in each part of the split pdf. Can be unequal if the num files and num pages are indivisble.
    """

    reader = PdfReader(input_pdf_path)
    total_pages = len(reader.pages)

    num_files = (total_pages + pages_per_file - 1) // pages_per_file
    base_name = os.path.splitext(os.path.basename(input_pdf_path))[0]
    output_dir = os.path.dirname(input_pdf_path)

    for i in range(num_files):
        start = i * pages_per_file
        end = min(start + pages_per_file, total_pages)

        writer = PdfWriter()
        for page_num in range(start, end):
            writer.add_page(reader.pages[page_num])

        output_pdf_path = os.path.join(output_dir, f"{base_name}_part_{i + 1}.pdf")
        with open(output_pdf_path, "wb") as f:
            writer.write(f)
        print(f"Created {output_pdf_path} with pages {start + 1} to {end}.")


def _finalize_pdf(pdf_path: str, pages_per_file=1000):
    """
    After creating a final merged PDF, check page count and split if needed.

    Args:
        pdf_path (str): path of the pdf being checked for page count.
        pages_per_file (int): default number of pages in a single file if the pdf has to be split
    """
    page_count = _get_pdf_page_count(pdf_path)
    if page_count > 2000:
        print(
            f"PDF had {page_count} pages, so it will be split into multiple parts and the original large PDF will be removed."
        )
        _split_pdf_by_page_count(pdf_path, pages_per_file=pages_per_file)
        return True

    else:
        print(
            f"There was no need of splitting the PDF. Total page count is {page_count}."
        )

        return False
