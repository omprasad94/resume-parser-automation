# Resume Parser Automation

Automatically extracts candidate details from resumes and saves them to Excel!

## What You Need
- Windows/Mac/Linux computer
- Python 3.11 or higher
- Internet connection (for initial setup)

## Installation Steps

### 1. Install Python
- Download from: https://www.python.org/downloads/
- **IMPORTANT**: Check "Add Python to PATH" during installation
- Verify: Open Command Prompt/Terminal and type `python --version`

### 2. Download This Folder
- Extract the ZIP file to your Desktop

### 3. Run the Setup Script

**Windows Users:**
- Double-click `setup.bat`

**Mac/Linux Users:**
- Open Terminal in this folder
- Run: `chmod +x setup.sh`
- Run: `./setup.sh`

### 4. Start the Automation

**Windows:**
- Double-click `start_resume_parser.bat`

**Mac/Linux:**
- Run: `./start_resume_parser.sh`

## How to Use
1. Start the automation (see step 4 above)
2. Download any resume (PDF or DOCX) to your Downloads folder
3. The automation will automatically extract details and save to `resume_tracker.xlsx`
4. Press Ctrl+C to stop the automation

## Customize
- To watch a different folder, edit line 147 in `resume_parser.py`
- To add more skills, edit the `skill_keywords` list in `resume_parser.py`

## Need Help?
Contact [Om Prasad Nayak] at [omprasad94@gmail.com]