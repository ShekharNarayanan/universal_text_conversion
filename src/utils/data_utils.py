'''
Utilities script. Contains elements that are used in the merge_files.py script.
Once the project path is specified, it will parse through all folders (including nested structures and zipped folders)-
- to extract all the text documents present. The text documents will be merged into one pdf file or multiple pdf files-
-if the page limit exceeds a certain amount.

'''
import os
from pathlib import Path
from docxcompose.composer import Composer
from docx import Document
from pypdf import PdfWriter, PdfReader
import pdfplumber
import zipfile
from docx2pdf import convert as docx2pdf_convert
from tqdm import tqdm

# set/ find project path
current_dir = Path.cwd().parent
if 'quote_matching' in str(current_dir):
    project_path = current_dir
else:
    project_path = current_dir / 'quote_matching'

input_data_path = project_path / 'data' / 'input'
output_data_path = project_path / 'data' / 'output'


def get_all_folder_paths():
    """
    Get the paths/location of all folders within the input data folder.
    """
    folder_paths = []
    for f in os.scandir(input_data_path):
        # Include directories and zip files as potential paths
        if f.is_dir() or (f.is_file() and f.name.lower().endswith('.zip')):
            folder_paths.append(f.path)
    return folder_paths

def extract_all_zips(folder_path:str):
    """Extracts the zip folders in the input folder. Accomodates for nested structure as well.

    Args:
        folder_path (str): the path of the folder
    """    
    
    extracted = True
    while extracted:
        extracted = False
        for root, _, files in os.walk(folder_path):
            for file in files:
                if file.lower().endswith('.zip'):
                    zip_path = os.path.join(root, file)
                    with zipfile.ZipFile(zip_path, 'r') as zip_ref:
                        zip_ref.extractall(root)

                    contents = os.listdir(root)
                    subfolders = [d for d in contents if os.path.isdir(os.path.join(root, d))]
                    if len(subfolders) == 1 and subfolders[0] == os.path.basename(root):
                        single_dir_path = os.path.join(root, subfolders[0])
                        for item in os.listdir(single_dir_path):
                            os.rename(os.path.join(single_dir_path, item), os.path.join(root, item))
                        os.rmdir(single_dir_path)

                    os.remove(zip_path)
                    extracted = True

            else:
                return
                

def get_all_text_files_in_folder(parent_folder_path:str, folders_to_ignore:list):
    """
    Get the paths of the text files within a folder. Ignores some folders that don't contain valid info if specified. 

    Args:
        parent_folder_path (str): refers to the path of the folder within which the text files need to be merged.
        folders_to_ignore (list): ignores folders mentioned in the list

    Returns:
        str: paths of the text files
    """    
  
    file_paths = []
    for root, _, files in os.walk(parent_folder_path):
        if any(folder_to_ignore.lower() in root.lower() for folder_to_ignore in folders_to_ignore):
            continue
        for file in files:
            if file.lower().endswith(('.docx', '.pdf', '.txt')):
                file_paths.append(os.path.join(root, file))
    return file_paths


def determine_file_format(file_paths:list):
    """
    Determines the file format of the text files. Includes txt, docx and pdf files.

    Args:
        file_paths (list): list of all filepaths in the folder
    Returns:
        bool: returns True or False for a specific file format
    """    
    has_docx = any(file.lower().endswith('.docx') for file in file_paths)
    has_pdf = any(file.lower().endswith('.pdf') for file in file_paths)
    has_txt = any(file.lower().endswith('.txt') for file in file_paths)
    return has_docx, has_pdf, has_txt

def merge_docs(input_paths, parent_folder_path, output_file_name="COMBINED_TEXT_FILE"):
    """Merge all docx files
    
    Args:
        input_paths (str): paths of the docx files to be merged
        parent_folder_path (str): path of the folder containing all the text files
        output_file_name (str, optional):  name of the output file. Defaults to "COMBINED_TEXT_FILE".
    """    
    # Merge all .docx files into one docx
    base_doc = Document(input_paths[0])
    composer = Composer(base_doc)
    print("\n")
    print("Merging docx files.....")
    for file_path in input_paths[1:]:
        doc = Document(file_path)
        composer.append(doc)

    output_folder_name = os.path.basename(parent_folder_path)
    output_dir = os.path.join(output_data_path, output_folder_name)
    os.makedirs(output_dir, exist_ok=True)
    output_docx_path = os.path.join(output_dir, f"{output_file_name}.docx")
    composer.save(output_docx_path)

    # Convert docx to pdf and remove docx
    pdf_path = docx_to_pdf(output_docx_path)
    os.remove(output_docx_path)

    print(f"Documents merged and converted to PDF: {pdf_path}")

    # Check page count and split if large
    finalize_pdf(pdf_path)

def merge_pdfs(input_paths:str, parent_folder_path:str, output_file_name="COMBINED_TEXT_FILE"):
    """Merge all pdf files

    Args:
        input_paths (str): paths of the pdfs to be merged
        parent_folder_path (str): path of the folder containing all the text files
        output_file_name (str, optional):  name of the output file. Defaults to "COMBINED_TEXT_FILE".
    """    
    # Directly merge PDFs
    writer = PdfWriter()

    print("\n")
    print("merging pdf files...")
    for file_path in input_paths:
        writer.append(file_path)

    output_folder_name = os.path.basename(parent_folder_path)
    output_dir = os.path.join(output_data_path, output_folder_name)
    os.makedirs(output_dir, exist_ok=True)
    output_path = os.path.join(output_dir, f"{output_file_name}.pdf")
    writer.write(output_path)
    writer.close()
    print(f"PDFs merged successfully into {output_path}")

    # Check page count and split if large
    finalize_pdf(output_path)


def merge_mixed_formats(doc_files:str, pdf_files:str, txt_files:str, parent_folder_path:str, output_file_name="COMBINED_TEXT_FILE"):
    """Merge all text files of different file formats

    Args:
        doc_files (str),pdf_files (str), txt_files (str): paths of text files based on their file formats
        parent_folder_path (str): path of the folder containing all the text files
        output_file_name (str, optional): name of the output file. Defaults to "COMBINED_TEXT_FILE".
    """    
    # Convert everything to docx first, then to pdf
    merged_doc = Document()

    print("\n")
    print("merging multiple file formats....")
    # Add docx files
    for doc_file in doc_files:
        temp_doc = Document(doc_file)
        for para in temp_doc.paragraphs:
            merged_doc.add_paragraph(para.text)

    # Add PDFs’ text
    for pdf_file in pdf_files:
        with pdfplumber.open(pdf_file) as pdf:
            for page in pdf.pages:
                text = page.extract_text() or ""
                for line in text.split("\n"):
                    merged_doc.add_paragraph(line)

    # Add TXT files
    for txt_file in txt_files:
        with open(txt_file, 'r', encoding='utf-8', errors='replace') as f:
            for line in f:
                merged_doc.add_paragraph(line.strip())

    output_folder_name = os.path.basename(parent_folder_path)
    output_dir = os.path.join(output_data_path, output_folder_name)
    os.makedirs(output_dir, exist_ok=True)
    output_docx_path = os.path.join(output_dir, f"{output_file_name}.docx")
    merged_doc.save(output_docx_path)

    # Convert docx to pdf and remove docx
    pdf_path = docx_to_pdf(output_docx_path)
    os.remove(output_docx_path)
    print(f"Mixed files merged and converted to PDF: {pdf_path}")

    # Check page count and split if large
    finalize_pdf(pdf_path)


def docx_to_pdf(docx_path:str):
    """
    Convert docx to pdf file

    Args:
        docx_path (str): path of docx file

    Returns:
        str: path of converted pdf file
    """    
    pdf_path = docx_path.replace(".docx", ".pdf")
    docx2pdf_convert(docx_path, pdf_path)
    return pdf_path

def get_pdf_page_count(pdf_path:str):
    """Get page count of pdf

    Args:
        pdf_path (str): the path of the pdf

    Returns:
        int: page count
    """    
    reader = PdfReader(pdf_path)
    return len(reader.pages)


def split_pdf_by_page_count(input_pdf_path:str, pages_per_file:int):
    """
    Splits a pdf with pages over the threshold limit into multiple pdf files. Used after all the merging is done. Used in finalize_pdf()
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

        output_pdf_path = os.path.join(output_dir, f"{base_name}_part_{i+1}.pdf")
        with open(output_pdf_path, "wb") as f:
            writer.write(f)
        print(f"Created {output_pdf_path} with pages {start+1} to {end}.")


def finalize_pdf(pdf_path:str, pages_per_file=3000):
    """
    After creating a final merged PDF, check page count and split if needed.

    Args:
        pdf_path (str): path of the pdf being checked for page count.
        pages_per_file (int): default number of pages in a single file if the pdf has to be split
    """
    page_count = get_pdf_page_count(pdf_path)
    if page_count > 2000:
        print(f"PDF had {page_count} pages, so it will be split into multiple parts and the original large PDF will be removed.")
        split_pdf_by_page_count(pdf_path, pages_per_file=pages_per_file])
        os.remove(pdf_path)
        
    else:
        print(f"There was no need of splitting the PDF. Total page count is {page_count}.")




