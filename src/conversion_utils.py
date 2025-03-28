"""
Conversion utilities script. Contains functions concerning conversion of file formats.

"""

import os
from docx import (
    Document as docx_Document,
)  # we import the class Document() from docx and spire, so we differentiate them here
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
from spire.doc import *
from spire.doc.common import *
from difflib import SequenceMatcher
from src.data_utils import _check_output_exists
import win32com.client as win32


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


def _extract_text(file_path: str) -> str:
    """
    Convert the given file to plain text using pypandoc.
    Return a single string with unnecessary whitespace removed.
    """
    raw_text = pypandoc.convert_file(file_path, to="plain")
    # Normalize further: remove punctuation and special chars
    raw_text = re.sub(r"[^\w\s]", "", raw_text)
    return " ".join(raw_text.split())


def _add_title_to_docx(temp_docx_path:str, file_index=1):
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
    title_text =  prefix + '_' + suffix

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


def _check_text_similarity_after_conversion(
    original_file_path: str,
    converted_file_path: str,
    similarity_threshold: float = 0.90,
):
    """
    Checks whether the converted file's text is sufficiently similar
    to the original file's text. Raises ValueError if similarity
    is below the specified threshold.

    NOTE: Will not check similarity between old and new docx files as the method to do that is redundant-
    no reasonable way to access raw text from it and compare it the text in docx.
    (We will have to use the doc to docx conversion library to extract the text, so similarity is bound to be the same)
    """

    if os.path.splitext(original_file_path)[1].lower().lstrip(".") == "doc":
        pass
    else:
        # 1) Extract text from the original file
        original_text = _extract_text(original_file_path)

        # 2) Extract text from the converted DOCX
        converted_text = _extract_text(converted_file_path)

        # 3) Compare with SequenceMatcher
        matcher = SequenceMatcher(None, original_text, converted_text)
        ratio = matcher.ratio()

        if ratio < similarity_threshold:
            # Remove the converted file and raise an error to stop the pipeline
            os.remove(converted_file_path)
            raise ValueError(
                f"Conversion from {original_file_path} lost content. "
                f"Similarity {ratio:.2f} is below threshold {similarity_threshold}."
            )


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
            # initialize word
            # path for docx file
            base = os.path.splitext(rtf_file)[0]
            converted_docx = base + "_temp.docx"

            # convert rtf to docx using spire.Doc
            doc = Document()

            # Load a RTF file
            doc.LoadFromFile(rtf_file)

            # Save the RTF file to a DOCX file
            doc.SaveToFile(converted_docx, FileFormat.Docx)
            doc.Close()

            # Check text similarity after conversion of file formats
            _check_text_similarity_after_conversion(
                original_file_path=rtf_file, converted_file_path=converted_docx
            )

            # Add title to the docx file
            _add_title_to_docx(converted_docx_path=converted_docx, file_index=i)

            os.remove(rtf_file)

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
            base_name = os.path.splitext(odt_file)[0]
            converted_docx = base_name + "_temp_for_merge.docx"

            # convert to docx
            pypandoc.convert_file(
                source_file=odt_file, to="docx", outputfile=converted_docx
            )

            # Check text similarity after conversion of file formats
            _check_text_similarity_after_conversion(
                original_file_path=odt_file, converted_file_path=converted_docx
            )

            # Add title to the docx file
            _add_title_to_docx(temp_docx_path=converted_docx, file_index=i)

            # remove odt file
            os.remove(odt_file)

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
            base_name = os.path.splitext(old_doc_file)[0]
            converted_docx = base_name + "_temp_for_merge.docx"

            # convert to docx
            doc2docx_convert(old_doc_file, converted_docx)

            # Add title to the docx file
            _add_title_to_docx(temp_docx_path=converted_docx, file_index=i)

            # remove old doc file
            os.remove(old_doc_file)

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

                # save converted docx file
                base_name = os.path.splitext(pdf_file)[0]
                converted_docx = base_name + "_temp_for_merge.docx"
                docx_for_pdfs.save(converted_docx)

                # Add title to the docx file
                _add_title_to_docx(temp_docx_path=converted_docx, file_index=i)

                # remove original pdf file
                os.remove(pdf_file)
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
                    docx_for_txt_files.add_paragraph(line.strip())

                # save converted docx file
                base_name = os.path.splitext(txt_file)[0]
                converted_docx = base_name + "_temp_for_merge.docx"
                docx_for_txt_files.save(converted_docx)

                # Add title to the docx file
                _add_title_to_docx(temp_docx_path=converted_docx, file_index=i)

                # remove original txt file
                # os.remove(txt_file)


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

    # check if output already exists
    output_dir, output_exists = _check_output_exists(parent_folder_path)
    if output_exists:
        return
    else:
        # Initialize empty docx which will store all the text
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
            for para in temp_docx.paragraphs:
                merged_docx.add_paragraph(para.text)

        # convert the final docx into pdf
        os.makedirs(output_dir, exist_ok=True)
        output_docx_path = os.path.join(output_dir, f"{output_file_name}.docx")
        merged_docx.save(output_docx_path)

        # Convert docx to pdf and remove docx
        pdf_path = _docx_to_pdf(output_docx_path)
        os.remove(output_docx_path)
        print(f"Files merged and converted to PDF: {os.path.splitext(pdf_path)[0]}")

        # Check page count and split if large
        _finalize_pdf(pdf_path)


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
        os.remove(pdf_path)

    else:
        print(
            f"There was no need of splitting the PDF. Total page count is {page_count}."
        )
