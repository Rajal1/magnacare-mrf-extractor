\# MagnaCare MRF Extractor



\## Project Overview

A Python-based data extraction and cleaning project for MagnaCare In-Network Machine-Readable Files (MRF).



The project processes large JSON files and converts healthcare pricing and provider information into structured Excel worksheets.



\## Technologies Used

\- Python

\- ijson – Streaming large JSON files

\- XlsxWriter – Generating Excel workbooks



\## Features

\- Extracts in-network negotiated rates.

\- Processes provider reference information.

\- Maps provider identifiers such as NPI and TIN.

\- Preserves healthcare billing information such as CPT codes.

\- Identifies missing values.

\- Tracks unresolved provider references.

\- Generates data quality and metadata reports.



\## Output Worksheets

The generated Excel workbook contains:



1\. \*\*In\_Network\_Rates\*\* – Negotiated rates and billing information.

2\. \*\*Provider\_Reference\*\* – Provider reference details.

3\. \*\*Data\_Quality\*\* – Missing-value and validation statistics.

4\. \*\*Metadata\*\* – Source file information.



\## Installation



Install the required Python packages:



```bash

pip install ijson xlsxwriter requests

```



\## Usage



Place the MagnaCare In-Network JSON file in the project directory.



Run:



```bash

python extract\_in\_network.py --output magnacare\_full\_output.xlsx

```



\## Note

The original MRF JSON file is large and is not included in this repository.



\## Purpose

This project demonstrates large-scale healthcare data extraction, data transformation, validation, and quality reporting using Python.

