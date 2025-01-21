'''
Merges all the text files into one single pdf or multiple pdf files depending on the pages in it.

'''

import os
import zipfile
from tqdm import tqdm
import time
from src.utils.data_utils import (
    get_all_folder_paths,
    get_all_text_files_in_folder,
    determine_file_format,
    merge_docs,
    merge_pdfs,
    merge_mixed_formats,
    extract_all_zips,
    input_data_path
)

# Start time for tracking how long the script takes to run
start_time = time.time()

# Handle any zip folders in input_data_path:
for f in os.scandir(input_data_path):
    if f.is_file() and f.name.lower().endswith('.zip'):
        # Extract it into a folder with the same name (without extension)
        folder_name = f.name.rsplit('.zip', 1)[0]
        extract_dir = os.path.join(input_data_path, folder_name)
        os.makedirs(extract_dir, exist_ok=True)
        with zipfile.ZipFile(f.path, 'r') as zip_ref:
            zip_ref.extractall(extract_dir)
        os.remove(f.path)
        # Now extract any nested zips in that new folder
        extract_all_zips(extract_dir)

# Now get the folder paths again after extracting top-level zips
all_folder_paths = get_all_folder_paths()

# loop through all proect folders and merge text files
for parent_folder_path in tqdm(all_folder_paths, desc="Processing and merging text files"):

    # check if a folder is actually a directory
    if not os.path.isdir(parent_folder_path):
        # If still not a directory for some reason, skip
        print(f"Skipping non-directory path: {parent_folder_path}")
        continue

    file_paths = get_all_text_files_in_folder(parent_folder_path, folders_to_ignore=['literature','__MACOSX']) # ignore irrelevant folders
    if not file_paths:
        print(f"No .docx, .pdf, or .txt files found in {parent_folder_path}")
        continue

    has_docx, has_pdf, has_txt = determine_file_format(file_paths)

    # check for file formats
    doc_files = [f for f in file_paths if f.lower().endswith('.docx')]
    pdf_files = [f for f in file_paths if f.lower().endswith('.pdf')]
    txt_files = [f for f in file_paths if f.lower().endswith('.txt')]

    # merge files based on the formats
    if has_docx and not has_pdf and not has_txt:
        merge_docs(doc_files, parent_folder_path=parent_folder_path, output_file_name="COMBINED_TEXT_FILE")
    elif has_pdf and not has_docx and not has_txt:
        merge_pdfs(pdf_files, parent_folder_path=parent_folder_path, output_file_name="COMBINED_TEXT_FILE")
    elif has_txt and not has_docx and not has_pdf:
        merge_mixed_formats([], [], txt_files, parent_folder_path=parent_folder_path, output_file_name="COMBINED_TEXT_FILE")
    else:
        merge_mixed_formats(doc_files, pdf_files, txt_files, parent_folder_path=parent_folder_path, output_file_name="COMBINED_TEXT_FILE")

end_time = time.time()
print("*"*100)
print(f"Script executed in {end_time - start_time:.2f} seconds.")
