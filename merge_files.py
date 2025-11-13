"""
Parses through all folders (including nested structures and zipped folders) to extract all the text documents present.
The text documents will be merged into one pdf file or multiple pdf files if the page limit exceeds a certain amount.

"""

import time
import os
from src.data_utils import (
    get_input_folder_paths,
    get_all_text_files_in_folder,
    extract_nested_zip_folders,
    get_all_zipfile_paths,
    determine_file_format,
    check_output_exists,
)
from src.conversion_utils import convert_evertything_to_docx, combine_docx_files_as_pdf
from src.data_utils import intermediate_output_data_path, copy_input_folders_to_intermediate
from pathlib import Path

# Start time for tracking how long the script takes to run
start_time = time.time()

# copy all input folders to intermediate folder, skipping existing files/folders
copy_input_folders_to_intermediate(
    src=os.path.abspath("data/input"),
    dst=os.path.abspath("data/intermediate_output"),
)

# get all parent folders in the intermediate output data path
all_folder_paths = get_input_folder_paths(input_data_path=intermediate_output_data_path)

# decide which folders should be ignored in the analysis
folders_to_ignore = ["literature", "__MACOSX"]

# currently used file formats
included_file_formats = ["pdf", "txt", "odt", "docx", "doc", "rtf"]

# extract info from all zipped folders
extracted_folders = []
for path in all_folder_paths:
    # If it's a top-level ZIP, extract it, and then use its extracted folder path in place.
    if os.path.isfile(path) and path.lower().endswith(".zip"):
        print("Extracting top-level zip file:", path)
        extracted_folder = os.path.splitext(path)[0]
        extract_nested_zip_folders(path, toFolder=extracted_folder)

        # Add the new (unzipped) folder to our fresh list
        extracted_folders.append(extracted_folder)

    else:
        # Not a ZIP → presumably a directory. Check whether that directory has any zipped files.
        zip_path = get_all_zipfile_paths(path)
        if zip_path is not None:
            print("Extracting nested zip inside:\n", path)
            extract_nested_zip_folders(zippedFile=zip_path, toFolder=path)

        # Either way, add this folder to the new list
        extracted_folders.append(path)

# overwrite `all_folder_paths` with the fresh list (that has replaced ZIP paths).
all_folder_paths = extracted_folders

# loop through all folders and merge text files
for parent_folder_path in all_folder_paths:
    print("*" * 100)
    print("Starting merging process for",Path(parent_folder_path).parts[-1])

    # get paths for all text files
    file_paths = get_all_text_files_in_folder(
        parent_folder_path,
        folders_to_ignore=folders_to_ignore,
        included_file_formats=included_file_formats,
    )

    if not file_paths:
        print(f"No .docx, .pdf, or .txt files found in {parent_folder_path}")
        continue

    # determine file formats
    has_docx, has_old_doc, has_odt, has_pdf, has_txt, has_rtf = determine_file_format(
        file_paths
    )

    # check if output already exists and skip the process if it does (make an empty folder if it doesn't)
    output_dir, output_exists = check_output_exists(parent_folder_path)
    if output_exists:
        print("output already exists.. moving to the next folder")
        continue

    # check for file formats before conversion
    old_doc_files = [f for f in file_paths if f.lower().endswith(".doc")]
    odt_files = [f for f in file_paths if f.lower().endswith(".odt")]
    pdf_files = [f for f in file_paths if f.lower().endswith(".pdf")]
    txt_files = [f for f in file_paths if f.lower().endswith(".txt")]
    rtf_files = [f for f in file_paths if f.lower().endswith(".rtf")]

    # convert all files to docx format
    convert_evertything_to_docx(
        old_doc_files=old_doc_files,
        odt_files=odt_files,
        pdf_files=pdf_files,
        txt_files=txt_files,
        rtf_files=rtf_files,
    )

    # get paths for all docx files after conversion
    file_paths = get_all_text_files_in_folder(
        parent_folder_path=parent_folder_path,
        folders_to_ignore=folders_to_ignore,
        included_file_formats=included_file_formats,
    )

    all_docx_files = [f for f in file_paths if f.lower().endswith(".docx")]

    # combine all docx files into a single pdf file
    combine_docx_files_as_pdf(
        docx_files=all_docx_files,
        parent_folder_path=parent_folder_path,
    )

end_time = time.time()

print(f"Script executed in {end_time - start_time:.2f} seconds.")
