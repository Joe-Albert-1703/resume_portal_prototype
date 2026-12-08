# Student Resume Portal (Prototype)

A small Flask application with a static HTML/CSS/JavaScript frontend. Student submissions are stored in an Excel workbook. The placement team can generate a ZIP containing one PDF per submitted student.

## Requirements
- Python 3.10+
- Windows, macOS or Linux

## Run it

```bash
# 1. Open a terminal in this folder
python -m venv .venv

# Windows
.venv\Scripts\activate

# macOS / Linux
source .venv/bin/activate

# 2. Install packages
pip install -r requirements.txt

# 3. Start the app
python app.py
```

Open http://127.0.0.1:5000 in your browser.

## Project structure

```text
resume_portal/
├── app.py
├── requirements.txt
├── README.md
├── static/
│   ├── index.html
│   ├── styles.css
│   └── app.js
├── data/
│   ├── resumes.xlsx        # created automatically on first run
│   └── photos/             # uploaded student photos
└── output/                 # reserved for generated files
```

## Workbook structure

The backend creates `data/resumes.xlsx` automatically, with five sheets:

- `Students`: one row per student and their contact details
- `Education`: one row per education entry
- `Experience`: one row per work experience
- `Projects`: one row per project
- `Extracurriculars`: one row per activity

The `student_id` column links the entries across sheets.

## Resume layout

The PDF renderer follows the supplied one-page template:
- College name/logo text at the top
- Student name centered below the divider
- Photo box in the top-right corner
- Professional Experience (omitted when no experience is entered)
- Education table
- Other Projects
- Extracurriculars (omitted when empty)
- Contact details along the bottom

The preview and ZIP generator call the same `make_pdf()` function, so they use the same layout.

## Prototype limitations / before real use

- The placement team page has no login. Do not expose this prototype publicly.
- It stores personal information and photos locally. Restrict access to the computer/folder and use HTTPS and access controls before deployment.
- This prototype does not edit an existing student's submission; each submission creates a new student record.
- The uploaded template shows a college logo and photo area. This prototype uses editable college-name text and a photo box; add your actual logo asset in `app.py` if required.
- Resume content is capped to keep the output to one page. If a student's details still overflow, the PDF generator rejects that resume and asks for shorter content rather than creating a second page.
- Back up `data/resumes.xlsx` and `data/photos/` regularly.
