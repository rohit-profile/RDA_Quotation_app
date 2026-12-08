RDA Quotation | Pest Shields

***Link Live----> https://rda-quotation-app.onrender.com ***

An Offline Flask-Based Application for Generating Professional Store Photo Reports in PowerPoint and PDF Formats.

RDA Quotation | Pest Shields is a simple, user-friendly, and offline desktop web application designed to organize store inspection photographs and automatically generate professional PowerPoint (PPT) presentations and PDF reports.

The application allows users to upload Major and Minor category photographs from multiple stores, customize report layouts, add company logos, configure image settings, preview reports, and download the generated documents.

It is especially useful for preparing store-wise inspection reports, pest control documentation, site visit reports, and photographic evidence reports.

Key Features
1. Multiple Upload Options
Upload one or multiple ZIP files at the same time.
Upload complete folders directly.
Upload individual Major and Minor photographs.
Process multiple stores in a single operation.
Automatically identify store names and organize photographs into the correct categories.
2. Automatic Report Generation
Generate professional PowerPoint presentations (.pptx).
Generate PDF reports (.pdf).
Automatically organize photographs store-wise.
Generate separate reports for each store.
Download individual reports or download all store reports together in a single ZIP file.
Maintain a consistent layout throughout the report.
3. Major and Minor Photo Management
Automatically arrange Major photographs before Minor photographs.
Keep Major and Minor sections separate.
Support multiple photographs in each category.
Automatically create additional pages when required.
Maintain the original photograph sequence as far as supported by the upload structure.
4. Custom Report Design

Customize the appearance of your reports with the following options:

Custom report heading.
Adjustable heading font size.
Custom heading and background colors.
Upload a company or department logo.
Configure the number of photographs per page.
Enable or disable automatic image numbering.
Select image fitting options.
5. Flexible Image Layouts

Choose the number of photographs displayed on each page:

Images Per Page	Layout
1	Full-page image
2	Two large images
4	2 × 2 grid
6	2 × 3 grid
9	3 × 3 grid

The application automatically adjusts the image layout according to the selected setting.

6. Image Fitting Options

Two image fitting modes are available:

Stretch: Adjusts the photograph to fill the allocated image area. This may change the original aspect ratio.
Original Shape: Maintains the photograph's original aspect ratio to prevent unwanted stretching or distortion.
7. Preview Before Download
Preview the report before downloading.
Review the selected heading and layout.
Check photograph arrangement.
Verify Major and Minor image sequences.
Make necessary changes before generating the final report.
System Requirements

Make sure your computer meets the following requirements:

Windows 10 or Windows 11 recommended.
Python 3.9 or newer.
Minimum 4 GB RAM recommended.
Sufficient disk space for uploaded photographs and generated reports.
A modern web browser such as Google Chrome, Microsoft Edge, or Firefox.
Required Python Libraries

The application uses the following Python packages:

Flask – Web application framework.
python-pptx – PowerPoint presentation generation.
Pillow – Image processing and resizing.

All required packages are listed in requirements.txt.

Installation Guide
Method 1: Manual Installation

Step 1: Clone or Download the Repository

bash
git clone <your-repo-url>


Step 2: Open the Project Directory

bash
cd <repo-folder>


Step 3: Install Required Dependencies

bash
pip install -r requirements.txt


Step 4: Start the Application

bash
python app.py

Method 2: Windows One-Click Installation

For Windows users, the project includes an installation batch file.

Download and extract the project.
Double-click install.bat.
Wait for the required Python packages to install.
Once installation is complete, the application is ready to run.

Note: An internet connection is required during the initial setup to download Python dependencies. After installation, the application is designed to work offline.

How to Run the Application

You can start the application using either method:

Option 1: Using Python

bash
python app.py


Option 2: Using the Windows Batch File

Double-click:

text
run.bat


Once the Flask server starts, open your web browser and visit:

http://127.0.0.1:5000

The application will open in your local browser.

Supported Upload Folder Structure

For best results, organize photographs using the following folder structure:

text
DPI12345_Store_Name.zip
│
└── DPI12345 Store Name/
    │
    ├── major/
    │   ├── photo1.jpg
    │   ├── photo2.jpg
    │   └── photo3.jpg
    │
    └── minor/
        ├── photo1.jpg
        ├── photo2.jpg
        └── photo3.jpg

Folder Organization Rules
The folder names must be major and minor.
Major photographs will appear before Minor photographs.
Both folders are optional; a store can contain only Major or only Minor photographs.
A single store folder can also be uploaded without creating a ZIP file.
Multiple store folders can be processed together.
For ZIP uploads, if the custom heading is left blank, the ZIP filename is used as the report heading.
Supported Image Formats

Common image formats supported by the image-processing workflow include:

JPG / JPEG
PNG
BMP
TIFF

Actual format support depends on the installed Pillow version and the image files provided.

Report Layout Rules

The application follows automatic layout rules to make reports clean and readable.

Setting	Description
1 Image	One photograph occupies the full page
2 Images	Two photographs expand to use the available page area
4 Images	Standard 2 × 2 grid
6 Images	2 × 3 grid
9 Images	3 × 3 grid
Major Section	Displayed first
Minor Section	Displayed after Major
Special Two-Image Layout

When a page contains two photographs:

If both photographs are landscape-oriented, they are arranged vertically (top and bottom).
If the photographs are not both landscape-oriented, they are arranged side by side.

This helps utilize the available page space efficiently.

Project Directory Structure
text
RDA-Quotation-Pest-Shields/
│
├── app.py
├── requirements.txt
├── install.bat
├── run.bat
├── logo.png
│
├── templates/
│   └── index.html
│
└── static/
    ├── style.css
    └── logo.png

Important Files
File	Purpose
app.py	Main Flask application and report-generation logic
requirements.txt	Required Python dependencies
install.bat	Windows installation script
run.bat	Windows application startup script
logo.png	Logo used in generated PPT/PDF reports
templates/index.html	Main web application interface
static/style.css	Application design and styling
static/logo.png	Logo displayed in the web interface
Typical Working Process
Launch the application on your computer.
Upload ZIP files, store folders, or individual photographs.
Organize photographs into Major and Minor categories.
Enter a custom report heading if required.
Upload a company logo if required.
Select the number of images per page.
Configure image numbering and image fitting options.
Preview the report.
Generate the PowerPoint and PDF reports.
Download individual reports or download all store reports in a ZIP file.
Offline Usage and Data Privacy

This application is designed to run locally on your computer using Flask.

The application runs on 127.0.0.1:5000.
No cloud hosting is required.
No external reporting service is required.
Internet access is needed only for the initial dependency installation.
Uploaded photographs can be processed locally.
Generated files can be saved directly to your computer.

Important: The application is intended for local use. Do not expose the Flask development server to a public network without appropriate security measures.

Troubleshooting

1. Python is not recognized

Install Python 3.9 or newer and enable the "Add Python to PATH" option during installation.

2. Required modules are missing

Run:

bash
pip install -r requirements.txt


3. Application is not opening

Check whether the Flask application is running successfully, then visit:

text
http://127.0.0.1:5000


4. Images are not appearing in the report

Verify that:

The uploaded images are valid.
The folder names are exactly major and minor.
The ZIP file is not corrupted.
The image format is supported.

5. Installation fails

Check your internet connection and Python installation, then retry the installation command.

Future Enhancement Ideas

The project can be extended with additional functionality, such as:

Automatic store code and store name detection.
Custom cover pages for every store.
Date and time on report pages.
Store-wise photograph count.
Automatic Major and Minor section headings.
Custom footer and page numbering.
Drag-and-drop photograph arrangement.
Bulk report generation for hundreds of stores.
Export options for additional document formats.
A standalone Windows EXE version without requiring users to manually install Python.
Project Purpose

The main objective of RDA Quotation | Pest Shields is to reduce the manual effort involved in preparing store-wise photographic reports.

Instead of manually inserting photographs into PowerPoint slides and exporting them as PDFs, users can upload their photographs, select their preferred settings, preview the output, and generate reports automatically.

Simple Upload. Smart Arrangement. Professional Reports.

License

Add your preferred open-source license here (for example, MIT License) if you intend to distribute this project publicly.

Developer

Project: RDA Quotation | Pest Shields
Technology: Python, Flask, HTML, CSS, python-pptx and Pillow
Platform: Windows / Local Web Browser
Deployment: Offline Local Application
