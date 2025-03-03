'''
Parses through all folders (including nested structures and zipped folders) to extract all the text documents present. 
The text documents will be merged into one pdf file or multiple pdf files if the page limit exceeds a certain amount.

'''
import time
import os
from src.utils.data_utils import (
    get_input_folder_paths,
    get_all_text_files_in_folder,
    extract_nested_zip,
    get_zipped_files,
    determine_file_format,
    merge_docs,
    merge_pdfs,
    merge_mixed_formats
)

# Start time for tracking how long the script takes to run
start_time = time.time()

# get all parent folders in the input path
all_folder_paths = get_input_folder_paths()

# decide which folders should be ignored in the analysis
folders_to_ignore = ['literature','__MACOSX']

# extract info from all zipped folders
for path_index,path in enumerate(all_folder_paths):

    # check for top level zip files
    if os.path.isfile(path) and path.lower().endswith('.zip'):
        print("Extracting top-level zip file", path)
        extract_nested_zip(path, toFolder=os.path.splitext(path)[0])

        # remove the folder path related to the zipped file 
        # and add the unzipped folder path in its place
        all_folder_paths.pop(path_index)
        all_folder_paths.append(path.split('.')[0])
        
        continue  # move on to the next folder_path in the list
    
    # Otherwise assume it's a directory and get zips inside *that* directory:
    zip_path  = get_zipped_files(path)
    if zip_path is not None:
        print("Extracting nested zip inside", path)
        extract_nested_zip(zippedFile=zip_path, toFolder=path)
    

# loop through all folders and merge text files
for parent_folder_path in all_folder_paths:

    print("*"*100)
    print("Starting merging process for", os.path.basename(parent_folder_path))
    print("*"*100)
    # get paths for all text files
    file_paths = get_all_text_files_in_folder(parent_folder_path, folders_to_ignore=folders_to_ignore) 

    if not file_paths:
        print(f"No .docx, .pdf, or .txt files found in {parent_folder_path}")
        continue
    
    # determine file formats
    has_docx, has_pdf, has_txt = determine_file_format(file_paths)

    # check for file formats
    doc_files = [f for f in file_paths if f.lower().endswith('.docx','.odt')]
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
