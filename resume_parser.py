import os
import re
import time
import pandas as pd
from pathlib import Path
import pdfplumber
from docx import Document
import spacy

# Load spaCy model for name extraction
nlp = spacy.load("en_core_web_sm")

class ResumeParser:
    def __init__(self, excel_path):
        self.excel_path = excel_path
        self.setup_excel()
    
    def setup_excel(self):
        """Create Excel file if it doesn't exist"""
        if not os.path.exists(self.excel_path):
            df = pd.DataFrame(columns=['Name', 'Phone', 'Email', 'Skills', 'File Name', 'Date Added'])
            df.to_excel(self.excel_path, index=False)
            print(f"✅ Created new Excel tracker: {self.excel_path}")
    
    def extract_text_from_pdf(self, file_path):
        """Extract text from PDF file"""
        text = ""
        try:
            with pdfplumber.open(file_path) as pdf:
                for page in pdf.pages:
                    text += page.extract_text() or ""
        except Exception as e:
            print(f"❌ Error reading PDF: {e}")
        return text
    
    def extract_text_from_docx(self, file_path):
        """Extract text from DOCX file"""
        text = ""
        try:
            doc = Document(file_path)
            for paragraph in doc.paragraphs:
                text += paragraph.text + "\n"
        except Exception as e:
            print(f"❌ Error reading DOCX: {e}")
        return text
    
    def extract_name(self, text):
        """Extract name using spaCy NER"""
        doc = nlp(text[:1000])  # Check first 1000 characters
        for ent in doc.ents:
            if ent.label_ == "PERSON":
                name = ent.text
                # Skip common non-name words or job titles
                if (name.lower() in ['details', 'detail', 'highlights', 'skills', 'experience', 'education', 'contact', 'phone', 'email', 'summary', 'objective', 'professional', 'bengaluru', 'karnataka', 'postman'] or
                    any(word in name.lower() for word in ['java', 'backend', 'developer', 'engineer', 'analyst', 'manager', 'specialist', 'senior', 'junior', 'lead', 'full', 'stack', 'frontend', 'software', 'computer', 'science', 'spring', 'boot', 'mysql', 'api', 'restful', 'database', 'junit', 'mockito', 'internship', 'academic', 'projects', 'communication', 'features'])):
                    continue
                return name
        return "Not Found"
    
    def extract_email(self, text):
        """Extract email using regex"""
        email_pattern = r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b'
        emails = re.findall(email_pattern, text)
        return emails[0] if emails else "Not Found"
    
    def extract_phone(self, text):
        """Extract phone number using multiple regex patterns"""
        # Multiple patterns to match various phone formats
        phone_patterns = [
            r'\b\d{10}\b',  # 1234567890
            r'\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b',  # 123-456-7890 or 123.456.7890 or 123 456 7890
            r'\(\d{3}\)\s*\d{3}[-.\s]\d{4}',  # (123) 456-7890
            r'\+\d{1,3}[-.\s]\d{3}[-.\s]\d{3}[-.\s]\d{4}',  # +1-123-456-7890
            r'\d{3}[-.\s]\d{3}[-.\s]\d{4}',  # 123-456-7890
        ]
        
        for pattern in phone_patterns:
            phones = re.findall(pattern, text)
            if phones:
                return phones[0]
        
        return "Not Found"
    
    def extract_skills(self, text):
        """Extract skills from common skill keywords"""
        # Common skills list (you can expand this)
        skill_keywords = [
            'python', 'java', 'javascript', 'c++', 'sql', 'html', 'css',
            'react', 'angular', 'node.js', 'django', 'flask', 'machine learning',
            'data analysis', 'excel', 'powerpoint', 'leadership', 'communication',
            'teamwork', 'project management', 'agile', 'scrum', 'git', 'aws',
            'azure', 'docker', 'kubernetes', 'tensorflow', 'pytorch'
        ]
        
        text_lower = text.lower()
        found_skills = []
        
        for skill in skill_keywords:
            if skill in text_lower:
                found_skills.append(skill.title())
        
        return ', '.join(found_skills) if found_skills else "Not Found"
    
    def parse_resume(self, file_path):
        """Main function to parse resume and extract all information"""
        print(f"\n📄 Processing: {os.path.basename(file_path)}")
        
        # Extract text based on file type
        if file_path.endswith('.pdf'):
            text = self.extract_text_from_pdf(file_path)
        elif file_path.endswith('.docx'):
            text = self.extract_text_from_docx(file_path)
        else:
            print(f"⚠️ Unsupported file format")
            return None
        
        print(f"Debug: First 500 chars of text: {text[:500]}")  # Debug print
        
        if not text:
            print("❌ No text extracted from file")
            return None
        
        # Extract information
        name = self.extract_name(text)
        if name == "Not Found":
            # Fallback: extract from filename
            filename = os.path.basename(file_path)
            name_candidate = filename.split('(')[0].strip()
            if ' ' in name_candidate:
                name = name_candidate.split()[0]
            else:
                parts = re.split(r'(?=[A-Z])', name_candidate)
                name = parts[1] if len(parts) > 1 else parts[0]
            print(f"Fallback name from filename: {name}")
        email = self.extract_email(text)
        phone = self.extract_phone(text)
        skills = self.extract_skills(text)
        
        candidate_data = {
            'Name': name,
            'Phone': phone,
            'Email': email,
            'Skills': skills,
            'File Name': os.path.basename(file_path),
            'Date Added': pd.Timestamp.now().strftime('%Y-%m-%d %H:%M:%S')
        }
        
        print(f"✅ Extracted - Name: {name}, Email: {email}, Phone: {phone}")
        return candidate_data
    
    def save_to_excel(self, candidate_data):
        """Save candidate data to Excel"""
        try:
            df = pd.read_excel(self.excel_path)
            new_df = pd.DataFrame([candidate_data])
            df = pd.concat([df, new_df], ignore_index=True)
            df.to_excel(self.excel_path, index=False)
            print(f"💾 Saved to Excel: {self.excel_path}\n")
        except Exception as e:
            print(f"❌ Error saving to Excel: {e}")

class ResumeFileHandler:
    """Handles file checking"""
    
    def __init__(self, parser, watch_folder):
        self.parser = parser
        self.watch_folder = watch_folder
        self.processed_files = set()
        self.last_check = set(os.listdir(watch_folder))  # Initial files
    
    def check_for_new_files(self):
        """Check for new files"""
        try:
            current_files = set(os.listdir(self.watch_folder))
        except Exception as e:
            print(f"❌ Error listing files: {e}")
            return
        
        new_files = current_files - self.last_check
        
        for filename in new_files:
            file_path = os.path.join(self.watch_folder, filename)
            print(f"📁 New file detected: {file_path}")
            
            # Check if it's a resume file (PDF or DOCX)
            if filename.lower().endswith(('.pdf', '.docx')) and file_path not in self.processed_files:
                print(f"📄 Processing resume: {os.path.basename(file_path)}")
                # Wait a bit to ensure file is fully written
                time.sleep(5)
                
                # Check if file is accessible
                if not os.path.exists(file_path):
                    print(f"❌ File not found after wait: {file_path}")
                    continue
                
                # Parse and save
                candidate_data = self.parser.parse_resume(file_path)
                if candidate_data:
                    self.parser.save_to_excel(candidate_data)
                    self.processed_files.add(file_path)
                else:
                    print(f"❌ Failed to parse: {os.path.basename(file_path)}")
        
        self.last_check = current_files

def main():
    print("🚀 Starting resume parser script")
    # Configuration
    DOWNLOADS_FOLDER = os.path.join(os.path.expanduser("~"), "Downloads")  # Your Downloads folder
    EXCEL_FILE = os.path.join(os.path.dirname(__file__), "resume_tracker.xlsx")
    
    print("=" * 60)
    print("🚀 RESUME PARSER AUTOMATION STARTED")
    print("=" * 60)
    print(f"📁 Watching folder: {DOWNLOADS_FOLDER}")
    print(f"📊 Excel tracker: {EXCEL_FILE}")
    print(f"📝 Monitoring for .pdf and .docx files...")
    print(f"⏹️  Press Ctrl+C to stop\n")
    
    # Initialize parser
    parser = ResumeParser(EXCEL_FILE)
    
    # Set up file handler
    if not os.path.exists(DOWNLOADS_FOLDER):
        print(f"❌ Downloads folder does not exist: {DOWNLOADS_FOLDER}")
        return
    
    file_handler = ResumeFileHandler(parser, DOWNLOADS_FOLDER)
    
    print("✅ File watcher started (polling mode)")
    
    try:
        while True:
            file_handler.check_for_new_files()
            time.sleep(2)  # Check every 2 seconds
    except KeyboardInterrupt:
        print("\n\n👋 Resume parser stopped")

if __name__ == "__main__":
    main()
    