# OCR Automation System

## Overview

OCR Automation System is a Python-based automation tool developed to reduce repetitive manual work in processing thousands of folders into formatted Excel reports.

This project was created from a real freelance workflow where images inside large numbers of folders had to be manually checked, inserted into Excel templates, and printed one by one. The manual process was time-consuming, repetitive, and exhausting.

To solve this problem, the system automates folder scanning, image processing, OCR extraction, and Excel report generation using Python and computer vision techniques.

---

## Key Highlights

- Built to automate a real freelance workflow
- Designed for processing approximately 20,000 folders
- Uses OCR and computer vision techniques
- Supports automated Excel report generation
- Implements multithreaded processing for efficiency
- Reduces repetitive manual work significantly

---

## Background Problem

The original workflow required:

- Opening folders manually
- Checking image contents one by one
- Inserting images into Excel templates
- Filling report information manually
- Printing reports individually

Each folder manually required approximately 4–6 minutes to process depending on the number of images and report details.

With approximately 20,000 folders to process, the workflow became inefficient, repetitive, and difficult to scale.

This project was developed to automate the process and improve workflow efficiency.

---

## Efficiency Improvement

The manual workflow required approximately:

- 4–6 minutes for a single folder
- Around 13–20 hours for processing 200 folders

After implementing the OCR Automation System:

- Approximately 10 folders can be processed in 3–6 minutes
- Large-scale folder processing became significantly faster and more manageable

The automation system helped reduce repetitive manual work and improved operational efficiency for large-scale report generation tasks.

---

## Features

- Automatic folder scanning
- OCR text extraction using Tesseract OCR
- Image preprocessing with OpenCV
- Automated Excel report generation
- Multithreaded image processing
- Logging and error handling system
- Automatic report file naming
- Support for large-scale folder processing

---

## Technologies

- Python
- OpenCV
- Tesseract OCR
- Pillow
- Openpyxl
- NumPy
- concurrent.futures

---

## System Workflow

1. User inputs folder ID through terminal
2. System scans target folders automatically
3. Images are detected and classified
4. OCR preprocessing is applied
5. Text information is extracted using Tesseract OCR
6. Images and extracted data are inserted into Excel templates
7. Final Excel reports are generated automatically

---

## OCR Preprocessing Pipeline

The OCR preprocessing pipeline includes:

- Deskew correction
- CLAHE contrast normalization
- Bilateral noise reduction
- Otsu thresholding

These preprocessing techniques help improve OCR accuracy on real-world images with inconsistent lighting and orientation.

---

## Architecture

```text
Folder Input
     ↓
Folder Scanner
     ↓
Image Detection
     ↓
OCR Preprocessing
     ↓
Tesseract OCR
     ↓
Data Extraction
     ↓
Excel Report Generation
```

---

## Sample Output

### Terminal Processing

![Terminal Run](assets/screenshots/terminal-run(1).png)

![Terminal Run 2](assets/screenshots/terminal-run(2).png)

### Excel Report Result

![Excel Output](assets/screenshots/excel-output(1).png)

![Excel Output 2](assets/screenshots/excel-output(2).png)

---

## Installation

Install required libraries:

```bash
pip install -r requirements.txt
```

---

## Run

```bash
python main.py
```

---

## Challenges & Learning

During development, several challenges were encountered, including OCR accuracy issues, inconsistent image quality, and handling large-scale folder processing efficiently.

Through this project, I learned more about:

- OCR preprocessing techniques
- Automation workflow development
- Multithreaded processing
- Image processing using OpenCV
- Real-world problem solving with Python
- Large-scale workflow optimization

---

## Future Improvements

Planned future improvements include:

- Desktop graphical user interface (GUI)
- Better OCR accuracy optimization
- Batch export management
- AI-based document classification
- Performance optimization for larger datasets

---

## Project Status

This project is actively being improved and expanded for better OCR accuracy and workflow scalability.

## Author

Developed by Muhammad Vaarel Enrico

GitHub: https://github.com/RELL160/ocr-automation-system

---

This project represents my interest in automation, computer vision, and solving real-world workflow problems using technology.