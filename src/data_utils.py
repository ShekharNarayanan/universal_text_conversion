"""
Data utilities script. Contains functions concerning extraction of all text files.

"""

import os
import zipfile
import re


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

def check_output_exists(parent_folder_path):
    """Checks if output folder already exists.

    Args:
        parent_folder_path (str): path to the output folder
    Returns:
        bool: returns True if output folder exists and False if it doesn't

    """
    output_folder_name = os.path.basename(parent_folder_path)
    output_dir = os.path.join(output_data_path, output_folder_name)

    # make output dir if it doesn't exist
    if not os.path.exists(output_dir):
            os.makedirs(output_dir, exist_ok=True)

    # check if there is a pdf file inside the output dir with 'COMBINED' in its name
    pdf_files = [
        f for f in os.listdir(output_dir) if f.lower().endswith(".pdf") and "combined" in f.lower()
    ]
    if pdf_files:
        return  output_dir, True
    else:
        # make output dir if it doesn't exist
        return  output_dir,False
