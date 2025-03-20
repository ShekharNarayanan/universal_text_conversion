"""
Utilities script. Contains elements that are used in the merge_files.py script.

"""

import os
from docx import (
    Document as docx_Document,
)  # we import the class Document() from docx and spire, so we differentiate them here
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


# set up path vars
input_data_path = r"data/input"
output_data_path = r"data/output"


def get_input_folder_paths():
    """
    Get the paths/location of all folders within the input data folder.
    """
    folder_paths = []
    for f in os.scandir(input_data_path):
        # Include directories and zip files as potential paths
        if f.is_dir() or (f.is_file() and f.name.lower().endswith(".zip")):
            folder_paths.append(f.path)
    return folder_paths


def extract_nested_zip_folders(zippedFile, toFolder):
    """Unzip a zip file and its contents, including nested zip files
    Delete the zip file(s) after extraction
    """
    with zipfile.ZipFile(zippedFile, "r") as zfile:
        zfile.extractall(path=toFolder)
    os.remove(zippedFile)
    for root, _, files in os.walk(toFolder):
        for filename in files:
            if re.search(r"\.zip$", filename):
                fileSpec = os.path.join(root, filename)
                if os.path.exists(fileSpec):
                    extract_nested_zip_folders(fileSpec, root)


def get_all_zipfile_paths(parent_folder_path):
    """Get all the zipped file paths from a parent folder

    Args:
        parent_folder_path (str): refers to the path of the folder within which the text files need to be merged.
        folders_to_ignore (list): ignores folders mentioned in the list

    Returns:
        filepath(str): the path for the zip files.
    """

    allfiles = [
        f
        for f in os.listdir(parent_folder_path)
        if os.path.isfile(os.path.join(parent_folder_path, f))
    ]
    for f in allfiles:
        if f.endswith(".zip"):
            return os.path.join(parent_folder_path, f)


def _extract_text(file_path: str) -> str:
    """
    Convert the given file to plain text using pypandoc.
    Return a single string with unnecessary whitespace removed.
    """
    raw_text = pypandoc.convert_file(file_path, to="plain")
    return " ".join(raw_text.split())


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
    (We will have to use the doc to docx conversion library to extract the text, so similarity is bound to be the same )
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

        # print(f"Text similarity: {ratio:.2f}")

        if ratio < similarity_threshold:
            # Remove the converted file and raise an error to stop the pipeline
            os.remove(converted_file_path)
            raise ValueError(
                f"Conversion from {original_file_path} lost content. "
                f"Similarity {ratio:.2f} is below threshold {similarity_threshold}."
            )


def get_all_text_files_in_folder(
    parent_folder_path: str,
    folders_to_ignore: list,
    included_file_formats=["pdf", "txt", "odt", "docx", "doc", "rtf"],
):
    """
    Get the paths of the text files within a folder. Ignores some folders that don't contain valid info if specified.

    Args:
        parent_folder_path (str): refers to the path of the folder within which the text files need to be merged.
        folders_to_ignore (list): ignores folders mentioned in the list

    Returns:
        str: paths of the text files
    """

    file_paths = []
    for sub_path, _, files in os.walk(parent_folder_path):
        if any(folder.lower() in sub_path.lower() for folder in folders_to_ignore):
            continue
        for file in files:
            if file.startswith("~$"):
                continue  # Skip temporary files

            # check file format belongs in included formats
            file_format = os.path.splitext(file)[1].lower().lstrip(".")
            if file_format in included_file_formats:
                file_paths.append(os.path.join(sub_path, file))
    return file_paths


def determine_file_format(file_paths: list):
    """
    Determines the file format of the text files. Includes txt, docx, odt and pdf files.

    Args:
        file_paths (list): list of all filepaths in the folder
    Returns:
        bool: returns True or False for a specific file format
    """

    has_docx = any(file.lower().endswith(".docx") for file in file_paths)
    has_old_doc = any(file.lower().endswith(".doc") for file in file_paths)
    has_odt = any(file.lower().endswith(".odt") for file in file_paths)
    has_pdf = any(file.lower().endswith(".pdf") for file in file_paths)
    has_txt = any(file.lower().endswith(".txt") for file in file_paths)
    has_rtf = any(file.lower().endswith(".rtf") for file in file_paths)

    return has_docx, has_old_doc, has_odt, has_pdf, has_txt, has_rtf


def _check_output_exists(parent_folder_path):
    """Checks if output folder already exists.

    Args:
        parent_folder_path (str): path to the output folder
    Returns:
        bool: returns True if output folder exists and False if it doesn't

    """
    output_folder_name = os.path.basename(parent_folder_path)
    output_dir = os.path.join(output_data_path, output_folder_name)

    # check if output already exists
    if os.path.exists(output_dir):
        print("output already exists.. moving to the next folder")
        return output_dir, True
    else:
        return output_dir, False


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
        for rtf_file in tqdm(
            rtf_files,
            total=len(rtf_files),
            desc="Converting all rtf files into docx",
        ):
            # initialize word
            # path for docx file
            base = os.path.splitext(rtf_file)[0]
            converted_docx = base + "_temp.docx"

            # convert rtf to docx using spire.Doc
            doc = Document()
            # Load a sample RTF file
            doc.LoadFromFile(rtf_file)

            # Save the RTF file to a DOCX file
            doc.SaveToFile(converted_docx, FileFormat.Docx)

            doc.Close()

            # Check text similarity after conversion of file formats
            _check_text_similarity_after_conversion(
                original_file_path=rtf_file, converted_file_path=converted_docx
            )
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
        for odt_file in tqdm(
            odt_files, total=len(odt_files), desc="Converting all odt files into docx"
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
        for old_doc_file in tqdm(
            old_doc_files,
            total=len(old_doc_files),
            desc="Converting all old_doc_files into docx",
        ):
            base_name = os.path.splitext(old_doc_file)[0]
            converted_docx = base_name + "_temp_for_merge.docx"

            # convert to docx
            doc2docx_convert(old_doc_file, converted_docx)

            # remove old doc file
            os.remove(old_doc_file)

        return converted_docx


def merge_mixed_formats(
    docx_files: str,
    old_doc_files: str,
    pdf_files: str,
    txt_files: str,
    rtf_files: str,
    odt_files: str,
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
        # Convert everything to docx first, then to pdf
        merged_docx = docx_Document()

        print("\n")
        print("Merging multiple file formats....")

        # Add docx files' text
        print("TOTAL DOCX FILES", len(docx_files))
        for docx_file in tqdm(
            docx_files,
            total=len(docx_files),
            desc="add docx files' contents into the main doc",
        ):
            # add text to the main doc
            temp_docx = docx_Document(docx_file)
            for para in temp_docx.paragraphs:
                merged_docx.add_paragraph(para.text)

        # Add old doc files' text
        print("TOTAL OLD_DOC FILES:", len(old_doc_files))

        if len(old_doc_files) > 0:
            # get path of converted docx file
            converted_docx_path = _old_docs_to_docx(old_doc_files)

            # open docx file
            old_doc_as_docx = docx_Document(converted_docx_path)

            # add text to the main doc
            print("Adding converted data to main doc")
            for para in old_doc_as_docx.paragraphs:
                merged_docx.add_paragraph(para.text)

        # Add PDFs’ text
        print("TOTAL PDF FILES:", len(pdf_files))
        if len(pdf_files) > 0:
            for pdf_file in tqdm(
                pdf_files,
                total=len(pdf_files),
                desc="add pdf files' contents into the main doc",
            ):
                try:
                    with pdfplumber.open(pdf_file) as pdf:
                        for page in pdf.pages:
                            text = page._extract_text() or ""
                            for line in text.split("\n"):
                                merged_docx.add_paragraph(line)
                except Exception as e:
                    # Optionally handle other exceptions
                    print(
                        f"Unexpected error reading {pdf_file}: {e}.\n Skipping to next pdf."
                    )
                    continue

        # Add TXT files
        print("TOTAL TXT FILES:", len(txt_files))
        if len(txt_files) > 0:
            for txt_file in tqdm(
                txt_files,
                total=len(txt_files),
                desc="add txt_files' contents into the main doc",
            ):
                with open(txt_file, "r", encoding="utf-8", errors="replace") as f:
                    for line in f:
                        merged_docx.add_paragraph(line.strip())

            # Add ODT files content
            print("TOTAL ODT FILES:", len(odt_files))

            if len(odt_files) > 0:
                # get path of converted docx file
                converted_docx_path = _odts_to_docx(odt_files)

                # add text to the main doc
                print("Adding converted data to main doc")
                odt_as_docx = docx_Document(converted_docx_path)
                for para in odt_as_docx.paragraphs:
                    merged_docx.add_paragraph(para.text)

        # Add rtf text files content
        print("TOTAL RTF FILES", len(rtf_files))
        if len(rtf_files) > 0:
            # get path of converted docx file
            converted_docx_path = _rtf_to_docx(rtf_files)

            # open docx file
            rtf_as_docx = docx_Document(converted_docx_path)

            # add text to the main doc
            print("Adding converted data to main doc")
            for para in rtf_as_docx.paragraphs:
                merged_docx.add_paragraph(para.text)

        # convert the final docx into pdf
        os.makedirs(output_dir, exist_ok=True)
        output_docx_path = os.path.join(output_dir, f"{output_file_name}.docx")
        merged_docx.save(output_docx_path)

        # Convert docx to pdf and remove docx
        pdf_path = _docx_to_pdf(output_docx_path)
        os.remove(output_docx_path)
        print(f"Mixed files merged and converted to PDF: {pdf_path}")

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
