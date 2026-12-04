# MCA Master Data Automation

A Python-based desktop automation project designed to automate the retrieval and export of company Master Data from the Ministry of Corporate Affairs (MCA) website.

## Project Overview

This project uses Python, PyAutoGUI and Pandas to automate repetitive MCA website operations, including company searches and exporting company details.

The automation keeps login and CAPTCHA handling manual.

## Features

- Opens the MCA website in Google Chrome.
- Supports manual login and CAPTCHA verification.
- Navigates to MCA Services and Master Data.
- Searches companies using Company Name.
- Uses image recognition to locate buttons and page elements.
- Exports company Master Data into Excel.
- Renames downloaded files using company names.
- Maintains a log of retrieved company records and download status.
- Supports processing multiple company records from Excel.

## Technologies Used

- Python
- Pandas
- PyAutoGUI
- OpenPyXL
- Pillow
- OpenCV
- Git and GitHub

## Project Structure

```text
MCA-Automation/
│
├── mcaPyAuto_batch.py
├── assets/
│   └── MCA reference images
│
├── requirements.txt
├── README.md
└── .gitignore
```

## Installation

### 1. Install Python

Install Python on your Windows computer.

### 2. Clone the repository

```bash
git clone https://github.com/novishal/MCA-Automation.git
```

### 3. Open the project folder

```bash
cd MCA-Automation
```

### 4. Create a virtual environment

```bash
python -m venv venv
```

### 5. Activate the virtual environment

```bash
venv\Scripts\activate
```

### 6. Install dependencies

```bash
pip install -r requirements.txt
```

## Input Excel Format

Create an Excel file named `testPyData.xlsx` in the project folder.

The Excel file must contain these columns:

| CIN | COMPANY NAME |
|---|---|
| Company CIN | Company Name |

Use your own authorized company records.

## How to Run

1. Make sure Google Chrome is installed.
2. Keep all required reference images in the script's working folder, using the exact filenames configured in the Python script.
3. Prepare `testPyData.xlsx`.
4. Run:

```bash
python mcaPyAuto_batch.py
```

5. Log in to the MCA website manually.
6. Complete CAPTCHA verification whenever prompted.
7. Follow the instructions displayed in the terminal.

## Output

The automation generates:

- `MCA_Retrieved_Details.xlsx` – Processing status and download log.
- Downloaded company Master Data Excel files in the configured Downloads folder.

## Important Notes

- This project uses PyAutoGUI and screen-based image recognition.
- Screen resolution, browser zoom and page layout can affect automation.
- Login and CAPTCHA verification are manual.
- Input and output Excel files are not included in this repository.
- Keep credentials and confidential company data private.
- Use the automation responsibly and follow MCA website terms and applicable requirements.

## Author

Vishal

## Repository

https://github.com/novishal/MCA-Automation
