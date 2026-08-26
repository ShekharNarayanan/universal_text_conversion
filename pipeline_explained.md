# Document merging pipeline : module overview

The pipeline is organized as a small Python codebase. The user runs one script (`merge_files.py`), which contains the overall sequence of operations and the tunable settings. The supporting code is split across two modules under `src/`, one concerned with locating files and one with transforming them. This document describes what each module is responsible for.

The pipeline operates over three directories. `data/input` holds the original submitted material and is never modified. `data/intermediate_output` holds a working copy on which all transformations are performed. `data/output` holds the finished merged documents, one folder per submission.

## `merge_files.py` : orchestration and configuration

This is the entry point. It copies the input material to the working directory, resolves any compressed archives, and then loops over submissions, calling into the two supporting modules in a fixed order: locate the documents, check whether the submission has already been processed, convert non-PDF formats, re-scan the folder to pick up the conversions, and merge.

Two settings are defined here. The first is the list of folder names to exclude from the search, currently `literature` (supporting reference material rather than submitted work) and `__MACOSX` (a metadata directory created automatically when folders are compressed on macOS). The second is the list of file extensions treated as documents, currently `pdf`, `docx`, `doc`, `odt`, `rtf` and `txt`. Everything else in a submission is ignored. These settings are currently hardcoded near the top of the script rather than held in a configuration file.

The script also reports the total running time on completion.

## `data_utils.py` : locating and organizing files

Handles everything that involves traversing the file system. Nothing in this module modifies document content.

**Copying to the working directory.** Input items are copied across one at a time. An item already present at the destination is skipped rather than overwritten, so that an interrupted run can be restarted without repeating completed work and without any risk to the originals.

**Identifying submissions.** The top level of the working directory is scanned, and each directory or `.zip` file found there is treated as one submission. Each produces one merged output document.

**Resolving archives.** A zip file is extracted to a directory of the same name, after which the extracted tree is walked to locate any further archives nested within it. This repeats until no compressed files remain. Each archive is deleted once its contents have been extracted, so that every submission is ultimately represented as a plain directory tree.

**Locating documents.** A submission directory is walked recursively and qualifying documents are collected. Three exclusions apply: any path containing an ignored folder name, any file whose extension is not on the included list, and temporary lock files written by word processors while a document is open (filenames beginning with `~$`).

**Checking for existing output.** Before a submission is processed, its output directory is derived from its folder name, created if it does not exist, and checked for a PDF whose name contains `COMBINED`. If one is present the submission is skipped. This makes the pipeline idempotent: a run that fails partway through can be restarted and will resume where it stopped.

**Identifying formats.** A helper reports which of the supported formats are present in a given set of file paths, so that only the conversions actually required are run.

## `conversion_utils.py` : format conversion, titling and merging

Contains the operations that alter document content.

**Format conversion.** Conversion is delegated to LibreOffice, invoked as a headless subprocess through its `soffice` command-line interface. Legacy `.doc`, OpenDocument `.odt`, Rich Text `.rtf` and plain text `.txt` files are each converted to `.docx`, and the source file is deleted afterwards so that the same document is not represented twice in the merged output. PDF files are passed through unconverted, preserving their original layout and pagination. The path to the `soffice` executable is defined at the top of the module and defaults to the standard Windows installation location; if the executable is not found, the pipeline reports this and exits rather than failing silently.

**Titling.** Each document receives a title before merging, consisting of its position in the merge sequence followed by its original filename, for instance `3_interview_transcript`. The title is applied differently depending on format. In `.docx` files a bold, centred, 16-point paragraph is constructed with `python-docx` and inserted at the top of the document body. In PDF files the title is rendered onto an overlay page with `reportlab` and merged onto the first page; the remaining pages are copied through unchanged.

**Merging.** Titled `.docx` files are converted to PDF and appended in sequence to a single output document using `pypdf`; files that were already PDFs are appended directly. Because LibreOffice does not always release a file handle immediately after reporting completion, each intermediate file is polled for up to five seconds until it can be opened for reading before being appended. Intermediate files are deleted immediately after use. The merged document is written to the submission's output directory as `COMBINED_TEXT_FILE.pdf`.

**Segmentation.** Merged documents exceeding 2,000 pages are divided into consecutive parts of at most 1,000 pages, named `COMBINED_TEXT_FILE_part_1.pdf` and so on, and the oversized original is deleted. Very large PDFs are slow to load and impractical for downstream parsing. If segmentation fails, the failure is reported and the run continues with the unsegmented file.

## How the modules compose

`merge_files.py` calls into `data_utils.py` to establish the working copy and to locate material, and into `conversion_utils.py` to convert, title and merge it. The two supporting modules do not call each other and have no knowledge of the pipeline as a whole; they are used as libraries by the entry-point script. Any single stage can therefore be modified or replaced without affecting the others.

## Known constraints

Documents are merged in the order returned by the recursive directory walk, which follows directory and filename ordering.

On Windows, the default maximum path length of 260 characters can be exceeded when a long storage path is combined with a deeply nested submission, and this surfaces during the copy to the working directory. Directory depth is reduced at that step to keep working paths within the limit. Shortening filenames is not an appropriate alternative, as the titles applied during merging are derived from them.