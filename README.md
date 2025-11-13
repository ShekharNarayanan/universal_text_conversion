# Universal Text Conversion :sparkles:
A repository for handling virtually **_all_** types unstructured text documents and converting them into docx or pdfs. Essentially parses through several nested folders (zipped or otherwise) to access all the text files and convert them to pdf. Used for the Department of Organization Studies.

**NOTE: Script functionalities are limited to Windows. Reliability of conversion is strictly based on third-party libraries used.**

## :zap: Features
1. **Automatic Zip Extraction**  
   - Handles top-level and nested ZIP archives.  
2. **Combining Different Formats**  
   - Merge DOC (1997-2003), DOCX, RTF, ODT, PDF, and TXT files together seamlessly.  
3. **Large File Splitting**  
   - Splits final PDFs if page counts exceed a chosen threshold, to keep them more manageable.  
4. **Ignore Irrelevant Folders and Corrupt Files**  
   - Skips merging text from specified folders (e.g., `literature`, `__MACOSX`) and skips merging corrupt docx/pdf files.

<img src="img/flowchart.png" alt="Flowchart" width="50%" height="50%">

## :wrench: Installation

### 1. Install Python
Make sure you have a suitable version of [Python 3.x](https://www.python.org/downloads/) installed.  
  Any version after 3.6 recommended.

### 2. Install miniconda (Recommended).
Install the miniconda package manager based on your operating system: [Conda](https://repo.anaconda.com/miniconda/)

### 3. Install Git
If you do not have Git installed, follow these steps:
- **Windows**: Download and run the installer from [git-scm.com](https://git-scm.com/download/win).  
- **macOS**: Install via [Homebrew](https://brew.sh/) with `brew install git`, or download the installer from [git-scm.com](https://git-scm.com/download/mac). 

## :rocket: Usage: 
Go to a desired folder location in your PC and open git bash. This can be done by right clicking and selecting `open git bash here`.

 ### 1. Clone the Repository
```bash
   git clone https://gitlab.uvt.nl/tsb-rst/universal_text_conversion.git
```
You can now close the git bash terminal. 

 ### 2. Create a Conda Environment and Install the requirements (Recommended)
 Next, open the miniconda terminal from the start menu and navigate to your project folder chosen in step 1. Then, we can create a conda environment. This step will use the `environment.yml` file and also install all the dependences with the channels meant to install them properly. This can be done using the code segments below. 


    cd path/to/your/project/folder

**The step below only has to be done once!**

      conda env create -f environment.yml



**The step below has to be done everytime you wish to run the scripts as it activates the environment!**

        conda activate universal_text_conversion


### 4. Run the merging script (make sure to have the input folders in place), see below for example:


    universal_text_conversion
      ├── data
      │   ├── input
      │   └── output
      ├── src
      │   ├── __init__.py
      │   └── data_utils.py
      │   └── conversion_utils.py
      ├── merge_files.py



To run the merging script, simply write the code below in the miniconda terminal

    python -m merge_files

### 5. Glimpses of output and different cases

#### 5.1 Rerunning for new input folders

The script will automatically check whether or not an output folder has been created, and if so, skips to the next folder. This comes handy and saves time when you have add new input folders.

![](img/output_img_1.PNG)

#### 5.2 Progress bar for updates

The python library `tqdm` was used to add a progress bar while the text files are merged.

![](img/output_img_2.PNG)

#### 5.3 Skipping corrupt files

The output will show you which pdfs/docx files are corrupt and could not be opened by the `pdfplumber` package and then skip to the next valid pdf file.

![](img/output_img_3.PNG)

## :book: Additional Notes
- If you have extremely large PDFs generated, the script will automatically split them to keep file sizes manageable.

- The default number of pages is set to `3000` for a part if the pdf has to be split. You can change this parameter in the `finalize_pdfs()` function in `data_utils.py` script.

And you're all set! 


For any questions, please contact s.narayanan@tilburguniversity.edu


    



