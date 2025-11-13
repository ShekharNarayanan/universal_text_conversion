"""
Conversion utilities script. Contains functions concerning conversion of file formats.

NOTE: Script functionalities are limited to Windows. Reliability of conversion is strictly based on third-party libraries used.

"""

import os
from docx import (
    Document as docx_Document,
)  # we import the class Document() from docx and spire, so we differentiate them here
from docx.oxml.text.paragraph import CT_P
from docx.oxml.table import CT_Tbl
from docx.text.paragraph import Paragraph
from docx.table import Table
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from pypdf import PdfWriter, PdfReader
import pdfplumber
import zipfile
from docx2pdf import convert as docx2pdf_convert
import re
import pypandoc
from tqdm import tqdm
from doc2docx import convert as doc2docx_convert
from spire.doc import Document as spire_Document
from spire.doc import FileFormat
# from spire.doc.common import FileFormat
from difflib import SequenceMatcher
from src.data_utils import  output_data_path
import win32com.client as win32
from pathlib import Path

#TODO: redo basename logic such that the intermediate output is saved in the intermediate output folder like:
# ... /data/intermediate_output/<folder_name>/file.docx; use parts from pathlib to do this
# clear pywin cache to avoid errors
def dispatch(app_name: str):
    try:
        from win32com import client

        app = client.gencache.EnsureDispatch(app_name)
    except AttributeError:
        # Corner case dependencies.
        import os
        import re
        import sys
        import shutil

        # Remove cache and try again.
        MODULE_LIST = [m.__name__ for m in sys.modules.values()]
        for module in MODULE_LIST:
            if re.match(r"win32com\.gen_py\..+", module):
                del sys.modules[module]
        shutil.rmtree(os.path.join(os.environ.get("LOCALAPPDATA"), "Temp", "gen_py"))
        from win32com import client

        app = client.gencache.EnsureDispatch(app_name)
    return app

dispatch(app_name="Word.Application")


    

def _add_title_to_docx(temp_docx_path: str, file_index=1):
    """
    Add title to the docx file. Title is a combination of file name and file index.
    Args:
        temp_docx_path (str): path of the temp docx file
        file_index (int): index of the file being processed
    """
    # title prefix
    prefix = str(file_index + 1)

    # title suffix
    suffix = os.path.splitext(os.path.basename(temp_docx_path))[0]
    suffix = suffix.split("_temp")[0]
    # extrct title suffix
    title_text = prefix + "_" + suffix

    # initialize as doc
    doc = docx_Document(temp_docx_path)

    # If there's at least one paragraph, check if the first one already has title_text
    if doc.paragraphs and doc.paragraphs[0].text.strip() == title_text:
        # The title is already there, so do nothing
        return

    if doc.paragraphs:
        # Insert a new paragraph BEFORE the first existing paragraph
        first_paragraph = doc.paragraphs[0]
        title_paragraph = first_paragraph.insert_paragraph_before(title_text)
    else:
        # If the doc is somehow empty, just add a paragraph at the end
        title_paragraph = doc.add_paragraph(title_text)

    # Style the paragraph: center alignment, bigger font, bold
    title_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in title_paragraph.runs:
        run.bold = True
        run.font.size = Pt(16)  # adjust font size as you like

    doc.save(temp_docx_path)



def _rtf_to_docx(rtf_files: str):
    """Converts rtf files to docx

    Args:
        rtf_files (str): paths of rtf files
    Returns:
        converted_docx (str): path of the converted docx file
    """
    if not rtf_files:
        return
    else:
        for i, rtf_file in enumerate(
            tqdm(
                rtf_files,
                total=len(rtf_files),
                desc="Converting all rtf files into docx",
            )
        ):
            # get output path for converted docx
            converted_docx = os.path.splitext(rtf_file)[0] + "_temp.docx"

            # initialize output docx file
            doc = spire_Document()

            # Load a RTF file
            doc.LoadFromFile(rtf_file)

            # Save the RTF file to a DOCX file
            doc.SaveToFile(converted_docx, FileFormat.Docx)
            doc.Close()

            # Add title to the docx file
            _add_title_to_docx(temp_docx_path=converted_docx, file_index=i)

            #os.remove(rtf_file)

        return converted_docx


def _odts_to_docx(odt_files: str):
    """Converts odt files to docx

    Args:
        odt_files (str): paths of odt files

    Returns:
        converted_docx (str): path of the converted docx file
    """
    if not odt_files:
        return
    else:
        for i, odt_file in enumerate(
            tqdm(
                odt_files,
                total=len(odt_files),
                desc="Converting all odt files into docx",
            )
        ):
            # get output path for converted docx
            converted_docx = os.path.splitext(odt_file)[0] + "_temp.docx"

            # convert to docx
            pypandoc.convert_file(
                source_file=odt_file, to="docx", outputfile=converted_docx
            )

            # Add title to the docx file
            _add_title_to_docx(temp_docx_path=converted_docx, file_index=i)

            # remove odt file
            #os.remove(odt_file)

        return converted_docx


def _old_docs_to_docx(old_doc_files: str):
    """ "
    Convert old doc files to docx
    Args:
        old_doc_files (str): paths of old doc files
    Returns:
        converted_docx (str): path of the converted docx file
    """
    if not old_doc_files:
        return
    else:
        for i, old_doc_file in enumerate(
            tqdm(
                old_doc_files,
                total=len(old_doc_files),
                desc="Converting all old_doc_files into docx",
            )
        ):
            # get output path for converted docx
            converted_docx = os.path.splitext(old_doc_file)[0] + "_temp.docx"

            # convert to docx
            doc2docx_convert(old_doc_file, converted_docx)

            # Add title to the docx file
            _add_title_to_docx(temp_docx_path=converted_docx, file_index=i)

            # remove old doc file
            #os.remove(old_doc_file)

        return converted_docx


def _pdf_to_docx(pdf_files: str):
    """Converts pdf files to docx

    Args:
        pdf_files (str): paths of pdf files
    """

    if not pdf_files:
        return
    else:
        for i, pdf_file in enumerate(
            tqdm(
                pdf_files,
                total=len(pdf_files),
                desc="converting pdfs to docx",
            )
        ):
            try:
                # initialize docx
                docx_for_pdfs = docx_Document()
                with pdfplumber.open(pdf_file) as pdf:
                    for page in pdf.pages:
                        text = page.extract_text() or ""
                        for line in text.split("\n"):
                            docx_for_pdfs.add_paragraph(line)

                # get output path for converted docx
                converted_docx = os.path.splitext(pdf_file)[0] + "_temp.docx"
                # save converted docx file
                docx_for_pdfs.save(converted_docx)

                # Add title to the docx file
                _add_title_to_docx(temp_docx_path=converted_docx, file_index=i)

                # remove original pdf file
                #os.remove(pdf_file)
            except Exception as e:
                # Optionally handle other exceptions
                print(
                    f"Unexpected error reading {pdf_file}: {e}.\n Skipping to next pdf."
                )
                continue


def _txt_to_docx(txt_files: str):
    """Converts txt files to docx

    Args:
        txt_files (str): paths of txt files
    """
    if not txt_files:
        return
    else:
        for i, txt_file in enumerate(
            tqdm(
                txt_files,
                total=len(txt_files),
                desc="add txt_files' contents into the main doc",
            )
        ):
            docx_for_txt_files = docx_Document()
            with open(txt_file, "r", encoding="utf-8", errors="replace") as f:
                for line in f:
                    try:
                        docx_for_txt_files.add_paragraph(line.strip())
                    except ValueError: # we sometimes get ValueError: Invalid XML character- likely due to invalid characters in the text file
                        #handle the string error
                        invalid_xml_chars_re = re.compile(
                            r"[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F]"
                        )
                        #retry
                        line_new = invalid_xml_chars_re.sub("", line)
                        docx_for_txt_files.add_paragraph(line_new.strip())

                
                # get output path for converted docx
                converted_docx = os.path.splitext(txt_file)[0] + "_temp.docx"

                # save converted docx file
                docx_for_txt_files.save(converted_docx)

                # Add title to the docx file
                _add_title_to_docx(temp_docx_path=converted_docx, file_index=i)

                # remove original txt file
                # #os.remove(txt_file)

def _iter_block_items(doc):
    """
    Yield each block (Paragraph or Table) in document order.
    """
    for child in doc.element.body.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, doc)
        elif isinstance(child, CT_Tbl):
            yield Table(child, doc)

def convert_evertything_to_docx(
    old_doc_files: str, pdf_files: str, txt_files: str, rtf_files: str, odt_files: str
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

    # Convert pdfs to docx and save
    print("TOTAL PDF FILES:", len(pdf_files))
    if len(pdf_files) > 0:
        # save all converted docx files
        _pdf_to_docx(pdf_files)

    print("TOTAL TXT FILES:", len(txt_files))
    if len(txt_files) > 0:
        _txt_to_docx(txt_files)


def combine_docx_files_as_pdf(
    docx_files: str,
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

    # initialize an empty docx file
    merged_docx = docx_Document()
    # Add text to the empty docx
    print("TOTAL DOCX FILES TO MERGE", len(docx_files))

    for docx_file in tqdm(
        docx_files,
        total=len(docx_files),
        desc="adding docx files' contents into the main doc",
    ):
        # add text to the main doc
        temp_docx = docx_Document(docx_file)

        # find out whether the block in the docx is a paragraph or a table and add it accordingly
        for block in _iter_block_items(temp_docx):
            if isinstance(block, Paragraph):
                # Add paragraph
                merged_docx.add_paragraph(block.text)
            elif isinstance(block, Table):
                # Add table
                old_tbl = block
                new_tbl = merged_docx.add_table(
                    rows=len(old_tbl.rows),
                    cols=len(old_tbl.columns)
                )

                # copy the cell text (formatting is a deeper topic)
                for r, row in enumerate(old_tbl.rows):
                    for c, cell in enumerate(row.cells):
                        new_tbl.rows[r].cells[c].text = cell.text

    # find total number of pages in the merged docx
    # merged_docx_page_count = merged_docx.page_count  # rough estimate: 30 paragraphs per page

    # convert the final docx into pdf
    output_docx_path = os.path.join(output_dir, f"{output_file_name}.docx")
    merged_docx.save(output_docx_path)

    # Convert docx to pdf and remove docx
    total_word_count  = sum(len(p.text.split()) for p in merged_docx.paragraphs)
    total_pages_approx = total_word_count // 500
# rough estimate: 30 paragraphs per page
    if total_pages_approx > 1000:
        print(f"Approximately {total_pages_approx} pages in the merged docx.This may take a while .... ")

    pdf_path = _docx_to_pdf(output_docx_path)
    #os.remove(output_docx_path)
    print(f"Files merged and converted to PDF: {os.path.splitext(pdf_path)[0]}")

    # Check page count and split if large
    try:
        _finalize_pdf(pdf_path)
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
    print("Converting to pdf...")
    docx2pdf_convert(docx_path, pdf_path)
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


def _finalize_pdf(pdf_path: str, pages_per_file=3000):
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
        #os.remove(pdf_path)

    else:
        print(
            f"There was no need of splitting the PDF. Total page count is {page_count}."
        )
