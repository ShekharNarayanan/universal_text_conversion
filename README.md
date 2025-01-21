# QUOTE_MATCHING :sparkles:

## Features
1. **Automatic Zip Extraction**  
   - Handles top-level and nested ZIP archives.  
2. **Combining Different Formats**  
   - Merge DOCX, PDF, and TXT files together seamlessly.  
3. **Large File Splitting**  
   - Splits final PDFs if page counts exceed 2000, to keep them more manageable.  
4. **Ignore Irrelevant Folders**  
   - Skips merging text from specified folders (e.g., `literature`, `__MACOSX`).

## :wrench: Installation

### 1. Install Python
- Make sure you have a suitable version of [Python 3.x](https://www.python.org/downloads/) installed.  
  Any version after 3.6 recommended.

### 2. Install miniconda (Recommended)
Install the miniconda package manager: [Conda](https://docs.conda.io/en/latest/miniconda.html)

## Usage: 

### 1. Clone the Repository
    ```bash
    git clone <YOUR-REPO-URL>
    ```
### 2. Change Directory to the Project Folder
    ```bash
    cd quote_matching
    ```

### 3. Create a Conda Environment (Recommended)
    ```bash
    conda create -n quote-matching 
    conda activate quote-matching
    ```

### 4. Install the requirements of the project
    ```bash
    pip install -r requirements.txt
    ```

### 5. Running the scripts (make sure to have the input folders in place), see below for example:

    ```css
    quote_matching
    ├── data
    │   ├── input
    │   │   ├── folder_1
    │   │   ├── folder_2
    │   │   └── some_archive.zip
    │   └── output
    └── src
        ├── utils
        │   ├── data_utils.py
        │   └── __init__.py
        └── merge_files.py

    ```

    To run the script, simply write the code below in the miniconda terminal
    ```bash
    python -m src.merge_files
    ```

For any questions, please contact s.narayanan@tilburguniversity.edu


    



