"""
Cover Letter Generator

A Python application that reads job details from Google Sheets and generates
customized cover letters for multiple jobs using AI (Kimi K2.5).
"""

import os
import sys
import argparse
import json
import re
from pathlib import Path
from typing import List, Dict, Optional, Tuple, Any
from datetime import datetime
from urllib.parse import urlparse

from google.oauth2.service_account import Credentials
import gspread
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

from config import Config

# Try to import PDF libraries
try:
    import pdfplumber
    PDFPLUMBER_AVAILABLE = True
except ImportError:
    PDFPLUMBER_AVAILABLE = False

try:
    import PyPDF2
    PYPDF2_AVAILABLE = True
except ImportError:
    PYPDF2_AVAILABLE = False

# Try to import OpenAI library (for Kimi API compatibility)
try:
    import openai
    OPENAI_AVAILABLE = True
except ImportError:
    OPENAI_AVAILABLE = False

# Try to import requests as fallback
try:
    import requests
    REQUESTS_AVAILABLE = True
except ImportError:
    REQUESTS_AVAILABLE = False


class CVReader:
    """Handles reading and parsing CV/Resume from PDF or text files."""
    
    @staticmethod
    def extract_text_from_pdf(pdf_path: str) -> str:
        """
        Extract text from a PDF file.
        
        Args:
            pdf_path: Path to the PDF file
            
        Returns:
            Extracted text from the PDF
        """
        if not os.path.exists(pdf_path):
            raise FileNotFoundError(f"PDF file not found: {pdf_path}")
        
        text = ""
        
        # Try pdfplumber first (better extraction)
        if PDFPLUMBER_AVAILABLE:
            try:
                with pdfplumber.open(pdf_path) as pdf:
                    for page in pdf.pages:
                        page_text = page.extract_text()
                        if page_text:
                            text += page_text + "\n"
                print(f"✓ Extracted text from PDF using pdfplumber: {pdf_path}")
                return text
            except Exception as e:
                print(f"  ⚠ pdfplumber failed: {e}, trying PyPDF2...")
        
        # Fallback to PyPDF2
        if PYPDF2_AVAILABLE:
            try:
                with open(pdf_path, 'rb') as file:
                    pdf_reader = PyPDF2.PdfReader(file)
                    for page in pdf_reader.pages:
                        text += page.extract_text() + "\n"
                print(f"✓ Extracted text from PDF using PyPDF2: {pdf_path}")
                return text
            except Exception as e:
                raise Exception(f"Failed to extract text from PDF: {e}")
        
        raise ImportError(
            "No PDF extraction library available. "
            "Please install pdfplumber or PyPDF2: pip install pdfplumber"
        )
    
    @staticmethod
    def read_text_file(file_path: str) -> str:
        """
        Read text from a text file.
        
        Args:
            file_path: Path to the text file
            
        Returns:
            Content of the text file
        """
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"Text file not found: {file_path}")
        
        with open(file_path, 'r', encoding='utf-8') as f:
            return f.read()
    
    @classmethod
    def load_cv(cls, pdf_path: Optional[str] = None, text_path: Optional[str] = None) -> str:
        """
        Load CV from PDF or text file.
        
        Args:
            pdf_path: Path to PDF CV file
            text_path: Path to text CV file
            
        Returns:
            CV text content
        """
        # Try PDF first if provided
        if pdf_path and os.path.exists(pdf_path):
            return cls.extract_text_from_pdf(pdf_path)
        
        # Try text file
        if text_path and os.path.exists(text_path):
            print(f"✓ Loaded CV from text file: {text_path}")
            return cls.read_text_file(text_path)
        
        # Check default locations
        default_pdf = 'cv.pdf'
        default_txt = 'sumit_cv_summary.txt'
        
        if os.path.exists(default_pdf):
            return cls.extract_text_from_pdf(default_pdf)
        
        if os.path.exists(default_txt):
            print(f"✓ Loaded CV from text file: {default_txt}")
            return cls.read_text_file(default_txt)
        
        raise FileNotFoundError(
            "No CV file found. Please provide a PDF or text file."
        )
    
    @staticmethod
    def parse_cv_to_profile(cv_text: str) -> Dict[str, Any]:
        """
        Parse CV text and extract key information for user profile.
        
        Args:
            cv_text: Full CV text content
            
        Returns:
            Dictionary with extracted profile information
        """
        profile = {
            'cv_full_text': cv_text,
            'name': CVReader._extract_name(cv_text),
            'email': CVReader._extract_email(cv_text),
            'phone': CVReader._extract_phone(cv_text),
            'linkedin': CVReader._extract_linkedin(cv_text),
        }
        return profile
    
    @staticmethod
    def _extract_name(text: str) -> str:
        """Extract name from CV text (first line or after 'Name:')."""
        lines = text.strip().split('\n')
        
        # Look for "Name:" pattern
        for line in lines[:10]:
            if 'name:' in line.lower() or 'profile:' in line.lower():
                match = re.search(r'(?:name|profile)[\s:]+([A-Za-z\s]+)', line, re.IGNORECASE)
                if match:
                    return match.group(1).strip()
        
        # Return first non-empty line if it looks like a name
        for line in lines:
            line = line.strip()
            if line and not line.startswith('**') and len(line) < 50:
                # Check if it looks like a name (no special chars)
                if re.match(r'^[A-Za-z\s\-]+$', line):
                    return line
        
        return ""
    
    @staticmethod
    def _extract_email(text: str) -> str:
        """Extract email address from text."""
        pattern = r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b'
        match = re.search(pattern, text)
        return match.group(0) if match else ""
    
    @staticmethod
    def _extract_phone(text: str) -> str:
        """Extract phone number from text."""
        # Match various phone formats
        patterns = [
            r'\+\d[\d\s\-\(\)]{8,20}',  # International format
            r'\(\d{3}\)\s*\d{3}[-\s]\d{4}',  # US format
            r'\d{3}[-\s]\d{3}[-\s]\d{4}',  # Simple US format
        ]
        for pattern in patterns:
            match = re.search(pattern, text)
            if match:
                return match.group(0).strip()
        return ""
    
    @staticmethod
    def _extract_linkedin(text: str) -> str:
        """Extract LinkedIn URL from text."""
        pattern = r'linkedin\.com/in/[a-zA-Z0-9\-]+'
        match = re.search(pattern, text)
        return f"linkedin.com/in/{match.group(0).split('/')[-1]}" if match else ""


class GoogleSheetsReader:
    """Handles reading job data from Google Sheets."""
    
    def __init__(self, credentials_path: str):
        """
        Initialize the Google Sheets reader.
        
        Args:
            credentials_path: Path to the service account JSON credentials file
        """
        self.credentials_path = credentials_path
        self.client = None
        self._authenticate()
    
    def _authenticate(self):
        """Authenticate with Google Sheets API."""
        scope = [
            'https://spreadsheets.google.com/feeds',
            'https://www.googleapis.com/auth/drive'
        ]
        
        try:
            creds = Credentials.from_service_account_file(
                self.credentials_path, scopes=scope
            )
            self.client = gspread.authorize(creds)
            print("✓ Successfully authenticated with Google Sheets")
        except Exception as e:
            print(f"✗ Authentication failed: {e}")
            raise
    
    def read_jobs_from_sheet(self, sheet_url: str, worksheet_name: str = None) -> List[Dict]:
        """
        Read job data from a Google Sheet.
        
        Args:
            sheet_url: The shareable URL of the Google Sheet
            worksheet_name: Optional name of the specific worksheet (tab)
            
        Returns:
            List of dictionaries containing job data
        """
        try:
            # Extract sheet key from URL
            sheet_key = self._extract_sheet_key(sheet_url)
            spreadsheet = self.client.open_by_key(sheet_key)
            
            # Select worksheet
            if worksheet_name:
                worksheet = spreadsheet.worksheet(worksheet_name)
            else:
                worksheet = spreadsheet.sheet1
            
            # Get all records as dictionaries
            records = worksheet.get_all_records()
            print(f"✓ Successfully read {len(records)} job(s) from Google Sheets")
            return records
            
        except Exception as e:
            print(f"✗ Failed to read from Google Sheets: {e}")
            raise
    
    def _extract_sheet_key(self, url: str) -> str:
        """Extract the sheet key from a Google Sheets URL."""
        # Handle different URL formats
        if '/d/' in url:
            # Format: https://docs.google.com/spreadsheets/d/SHEET_ID/edit
            return url.split('/d/')[1].split('/')[0]
        elif 'key=' in url:
            # Format: https://docs.google.com/spreadsheet/ccc?key=SHEET_ID
            return url.split('key=')[1].split('&')[0]
        else:
            raise ValueError("Invalid Google Sheets URL format")


class CoverLetterGenerator:
    """Generates customized cover letters using Kimi K2.5 AI."""
    
    def __init__(self, api_key: str, model: str = "kimi-coding/k2p5", base_url: str = None):
        """
        Initialize the cover letter generator.
        
        Args:
            api_key: Kimi/Moonshot API key
            model: The LLM model to use (default: kimi-coding/k2p5)
            base_url: API base URL (default: https://api.moonshot.cn/v1)
        """
        self.api_key = api_key
        self.model = model
        self.base_url = base_url or "https://api.moonshot.cn/v1"
        
        # Initialize OpenAI client with Kimi base URL (if using openai library)
        if OPENAI_AVAILABLE:
            self.client = openai.OpenAI(
                api_key=api_key,
                base_url=self.base_url
            )
        else:
            self.client = None
    
    def generate_cover_letter(
        self, 
        job_data: Dict, 
        user_profile: Dict, 
        template_content: str
    ) -> str:
        """
        Generate a customized cover letter using Kimi AI.
        
        Args:
            job_data: Dictionary containing job details
            user_profile: Dictionary containing user's professional profile
            template_content: Base template structure
            
        Returns:
            Generated cover letter text
        """
        # Construct the prompt
        prompt = self._construct_prompt(job_data, user_profile, template_content)
        
        try:
            if self.client:
                # Use OpenAI-compatible library
                response = self.client.chat.completions.create(
                    model=self.model,
                    messages=[
                        {
                            "role": "system",
                            "content": "You are a professional cover letter writer. Create compelling, personalized cover letters that highlight relevant skills and experiences."
                        },
                        {
                            "role": "user",
                            "content": prompt
                        }
                    ],
                    temperature=0.7,
                    max_tokens=1500
                )
                cover_letter = response.choices[0].message.content.strip()
            elif REQUESTS_AVAILABLE:
                # Fallback to direct HTTP request
                cover_letter = self._generate_via_http(prompt)
            else:
                raise ImportError("No HTTP client available. Please install 'openai' or 'requests' library.")
            
            print(f"  ✓ Generated cover letter for {job_data.get('company_name', 'Unknown Company')}")
            return cover_letter
            
        except Exception as e:
            print(f"  ✗ Failed to generate cover letter: {e}")
            raise
    
    def _generate_via_http(self, prompt: str) -> str:
        """Generate cover letter using direct HTTP request."""
        headers = {
            "Authorization": f"Bearer {self.api_key}",
            "Content-Type": "application/json"
        }
        
        data = {
            "model": self.model,
            "messages": [
                {
                    "role": "system",
                    "content": "You are a professional cover letter writer. Create compelling, personalized cover letters that highlight relevant skills and experiences."
                },
                {
                    "role": "user",
                    "content": prompt
                }
            ],
            "temperature": 0.7,
            "max_tokens": 1500
        }
        
        response = requests.post(
            f"{self.base_url}/chat/completions",
            headers=headers,
            json=data,
            timeout=120
        )
        response.raise_for_status()
        result = response.json()
        return result['choices'][0]['message']['content'].strip()
    
    def _construct_prompt(
        self, 
        job_data: Dict, 
        user_profile: Dict, 
        template_content: str
    ) -> str:
        """Construct the AI prompt for cover letter generation."""
        
        # Check if we have full CV text
        cv_text = user_profile.get('cv_full_text', '')
        
        profile_section = f"""USER PROFILE:
Name: {user_profile.get('name', 'N/A')}
Email: {user_profile.get('email', 'N/A')}
Phone: {user_profile.get('phone', 'N/A')}
LinkedIn: {user_profile.get('linkedin', 'N/A')}

Current Role: {user_profile.get('current_role', 'N/A')}
Years of Experience: {user_profile.get('years_experience', 'N/A')}
Industry: {user_profile.get('industry', 'N/A')}

Key Skills:
{user_profile.get('key_skills', 'N/A')}

Recent Achievements:
{user_profile.get('achievements', 'N/A')}

Education:
{user_profile.get('education', 'N/A')}

Career Summary:
{user_profile.get('career_summary', 'N/A')}

Soft Skills:
{user_profile.get('soft_skills', 'N/A')}

Tools & Technologies:
{user_profile.get('tools_technologies', 'N/A')}
"""

        # Add full CV if available
        if cv_text:
            profile_section += f"""

FULL CV/RESUME:
{cv_text[:4000]}  # Limit CV text to avoid token limits
"""

        prompt = f"""Generate a professional cover letter based on the following information:

{profile_section}

JOB DETAILS:
Company: {job_data.get('company_name', 'N/A')}
Job Title: {job_data.get('job_title', 'N/A')}
Department: {job_data.get('department', 'N/A')}
Location: {job_data.get('location', 'N/A')}

Job Description:
{job_data.get('job_description', 'N/A')}

Requirements:
{job_data.get('requirements', 'N/A')}

Preferred Qualifications:
{job_data.get('preferred_qualifications', 'N/A')}

Company Values/Mission:
{job_data.get('company_values', 'N/A')}

HIRING MANAGER (if known):
Name: {job_data.get('hiring_manager_name', 'Hiring Manager')}
Title: {job_data.get('hiring_manager_title', '')}

TEMPLATE STRUCTURE TO FOLLOW:
{template_content}

INSTRUCTIONS:
1. Customize the cover letter specifically for this job and company
2. Highlight the most relevant skills and experiences from the user profile
3. Show enthusiasm for the role and company
4. Address how the user meets the key requirements
5. Use a professional yet personable tone
6. Keep it concise (300-500 words)
7. Follow the template structure provided
8. Use real information from the CV, don't make up experiences

Generate the complete cover letter now:"""

        return prompt


class DocumentExporter:
    """Handles exporting cover letters to various formats."""
    
    @staticmethod
    def save_as_docx(content: str, output_path: str, job_data: Dict) -> str:
        """
        Save cover letter as a Word document.
        
        Args:
            content: The cover letter text
            output_path: Path to save the document
            job_data: Job details for naming
            
        Returns:
            Path to the saved file
        """
        try:
            doc = Document()
            
            # Set up document margins
            sections = doc.sections
            for section in sections:
                section.top_margin = Inches(1)
                section.bottom_margin = Inches(1)
                section.left_margin = Inches(1)
                section.right_margin = Inches(1)
            
            # Add content
            paragraphs = content.split('\n')
            
            for para_text in paragraphs:
                if para_text.strip():
                    p = doc.add_paragraph()
                    
                    # Check if this looks like a header (all caps or ends with colon)
                    if para_text.isupper() or para_text.endswith(':'):
                        run = p.add_run(para_text)
                        run.bold = True
                        run.font.size = Pt(12)
                    else:
                        run = p.add_run(para_text)
                        run.font.size = Pt(11)
                    
                    # Formatting
                    p_format = p.paragraph_format
                    p_format.space_after = Pt(6)
                    p_format.space_before = Pt(6)
                    
                    # Check if it should be right-aligned (date, contact info)
                    if any(keyword in para_text.lower() for keyword in ['@', 'phone:', 'email:', 'date:']):
                        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            
            # Save document
            doc.save(output_path)
            return output_path
            
        except Exception as e:
            print(f"✗ Failed to save Word document: {e}")
            raise
    
    @staticmethod
    def save_as_txt(content: str, output_path: str) -> str:
        """
        Save cover letter as a text file.
        
        Args:
            content: The cover letter text
            output_path: Path to save the file
            
        Returns:
            Path to the saved file
        """
        try:
            with open(output_path, 'w', encoding='utf-8') as f:
                f.write(content)
            return output_path
        except Exception as e:
            print(f"✗ Failed to save text file: {e}")
            raise


class TemplateManager:
    """Manages cover letter templates."""
    
    def __init__(self, templates_dir: str = "templates"):
        """
        Initialize the template manager.
        
        Args:
            templates_dir: Directory containing template files
        """
        self.templates_dir = Path(templates_dir)
        self.templates_dir.mkdir(exist_ok=True)
    
    def load_template(self, template_name: str) -> str:
        """
        Load a template file.
        
        Args:
            template_name: Name of the template file
            
        Returns:
            Template content as string
        """
        template_path = self.templates_dir / template_name
        
        if not template_path.exists():
            print(f"Template '{template_name}' not found. Using default template.")
            return self._get_default_template()
        
        with open(template_path, 'r', encoding='utf-8') as f:
            return f.read()
    
    def list_templates(self) -> List[str]:
        """List all available templates."""
        if not self.templates_dir.exists():
            return []
        
        return [f.name for f in self.templates_dir.iterdir() 
                if f.is_file() and f.suffix in ['.txt', '.md', '.template']]
    
    def _get_default_template(self) -> str:
        """Return the default template content."""
        return """[Your Name]
[Your Email]
[Your Phone]
[Date]

[Hiring Manager Name]
[Company Name]

Dear [Hiring Manager Name],

Opening paragraph: Express enthusiasm for the role and company, mention how you found the position.

Body paragraph 1: Highlight relevant experience and skills that match the job requirements.

Body paragraph 2: Discuss specific achievements and how they relate to the company's needs.

Closing paragraph: Express interest in an interview, thank them for their time.

Sincerely,
[Your Name]"""


class CoverLetterApp:
    """Main application class that orchestrates the cover letter generation process."""
    
    def __init__(self, config: Config):
        """
        Initialize the application.
        
        Args:
            config: Configuration object
        """
        self.config = config
        self.sheets_reader = GoogleSheetsReader(config.GOOGLE_CREDENTIALS_PATH)
        self.letter_generator = CoverLetterGenerator(
            api_key=config.KIMI_API_KEY,
            model=config.KIMI_MODEL,
            base_url=config.KIMI_BASE_URL
        )
        self.template_manager = TemplateManager(config.TEMPLATES_DIR)
        self.exporter = DocumentExporter()
    
    def load_and_parse_cv(self, pdf_path: Optional[str] = None, text_path: Optional[str] = None) -> Dict[str, Any]:
        """
        Load CV from file and parse it.
        
        Args:
            pdf_path: Path to PDF CV file
            text_path: Path to text CV file
            
        Returns:
            Updated user profile with CV information
        """
        try:
            # Load CV text
            cv_text = CVReader.load_cv(pdf_path, text_path)
            
            # Parse CV and update profile
            parsed_profile = CVReader.parse_cv_to_profile(cv_text)
            
            # Merge with existing profile (config takes precedence)
            for key, value in parsed_profile.items():
                if value and (key not in self.config.USER_PROFILE or not self.config.USER_PROFILE.get(key)):
                    self.config.USER_PROFILE[key] = value
            
            # Store full CV text
            self.config.USER_PROFILE['cv_full_text'] = cv_text
            
            print(f"✓ CV loaded and parsed successfully")
            return self.config.USER_PROFILE
            
        except FileNotFoundError:
            print("⚠ No CV file found. Using profile from config.py only.")
            return self.config.USER_PROFILE
        except Exception as e:
            print(f"⚠ Error loading CV: {e}. Using profile from config.py only.")
            return self.config.USER_PROFILE
    
    def run(
        self, 
        sheet_url: str, 
        template_name: str = "default.txt",
        output_format: str = "docx",
        output_dir: str = "output",
        worksheet_name: str = None,
        cv_pdf_path: Optional[str] = None,
        cv_text_path: Optional[str] = None
    ) -> List[str]:
        """
        Run the complete cover letter generation process.
        
        Args:
            sheet_url: Google Sheets URL
            template_name: Name of the template to use
            output_format: Output format (docx, txt)
            output_dir: Directory to save output files
            worksheet_name: Specific worksheet name to read from
            cv_pdf_path: Path to CV PDF file
            cv_text_path: Path to CV text file
            
        Returns:
            List of paths to generated files
        """
        print("\n" + "="*60)
        print("COVER LETTER GENERATOR - Kimi K2.5")
        print("="*60 + "\n")
        
        # Create output directory
        output_path = Path(output_dir)
        output_path.mkdir(exist_ok=True)
        
        # Step 1: Load and parse CV
        print("Step 1: Loading CV/Resume...")
        user_profile = self.load_and_parse_cv(cv_pdf_path, cv_text_path)
        print(f"  ✓ Profile ready for: {user_profile.get('name', 'Unknown')}\n")
        
        # Step 2: Read job data from Google Sheets
        print("Step 2: Reading job data from Google Sheets...")
        jobs = self.sheets_reader.read_jobs_from_sheet(sheet_url, worksheet_name)
        
        if not jobs:
            print("No jobs found in the spreadsheet.")
            return []
        
        # Step 3: Load template
        print(f"\nStep 3: Loading template '{template_name}'...")
        template_content = self.template_manager.load_template(template_name)
        
        # Step 4: Generate cover letters
        print(f"\nStep 4: Generating cover letters for {len(jobs)} job(s) using Kimi K2.5...\n")
        generated_files = []
        
        for idx, job in enumerate(jobs, 1):
            print(f"Processing job {idx}/{len(jobs)}: {job.get('job_title', 'Unknown')} at {job.get('company_name', 'Unknown')}")
            
            try:
                # Generate cover letter
                cover_letter = self.letter_generator.generate_cover_letter(
                    job,
                    user_profile,
                    template_content
                )
                
                # Create filename
                company_name = job.get('company_name', 'Unknown').replace(' ', '_').replace('/', '_')
                job_title = job.get('job_title', 'Position').replace(' ', '_').replace('/', '_')
                timestamp = datetime.now().strftime('%Y%m%d')
                filename_base = f"{timestamp}_{company_name}_{job_title}"
                
                # Save in requested format
                if output_format.lower() == 'docx':
                    file_path = output_path / f"{filename_base}.docx"
                    self.exporter.save_as_docx(cover_letter, str(file_path), job)
                else:
                    file_path = output_path / f"{filename_base}.txt"
                    self.exporter.save_as_txt(cover_letter, str(file_path))
                
                generated_files.append(str(file_path))
                print(f"  ✓ Saved: {file_path}\n")
                
            except Exception as e:
                print(f"  ✗ Failed to process job {idx}: {e}\n")
                continue
        
        # Summary
        print("="*60)
        print(f"GENERATION COMPLETE")
        print("="*60)
        print(f"Total jobs processed: {len(jobs)}")
        print(f"Successfully generated: {len(generated_files)}")
        print(f"Output directory: {output_path.absolute()}")
        print("="*60 + "\n")
        
        return generated_files


def load_user_profile(profile_path: str) -> Dict:
    """Load user profile from a JSON file."""
    with open(profile_path, 'r', encoding='utf-8') as f:
        return json.load(f)


def main():
    """Main entry point for the application."""
    parser = argparse.ArgumentParser(
        description="Generate customized cover letters from Google Sheets job data using Kimi K2.5 AI"
    )
    parser.add_argument(
        '--sheet-url', '-u',
        required=True,
        help='Google Sheets URL containing job data'
    )
    parser.add_argument(
        '--template', '-t',
        default='default.txt',
        help='Template file to use (default: default.txt)'
    )
    parser.add_argument(
        '--format', '-f',
        choices=['docx', 'txt'],
        default='docx',
        help='Output format (default: docx)'
    )
    parser.add_argument(
        '--output', '-o',
        default='output',
        help='Output directory (default: output)'
    )
    parser.add_argument(
        '--worksheet', '-w',
        help='Specific worksheet/tab name in the spreadsheet'
    )
    parser.add_argument(
        '--profile', '-p',
        help='Path to user profile JSON file (overrides config)'
    )
    parser.add_argument(
        '--cv-pdf', '-c',
        help='Path to CV/Resume PDF file'
    )
    parser.add_argument(
        '--cv-text',
        help='Path to CV/Resume text file'
    )
    
    args = parser.parse_args()
    
    # Load configuration
    config = Config()
    
    # Override profile if provided
    if args.profile:
        config.USER_PROFILE = load_user_profile(args.profile)
    
    # Validate configuration
    config.validate()
    
    # Run application
    app = CoverLetterApp(config)
    generated_files = app.run(
        sheet_url=args.sheet_url,
        template_name=args.template,
        output_format=args.format,
        output_dir=args.output,
        worksheet_name=args.worksheet,
        cv_pdf_path=args.cv_pdf,
        cv_text_path=args.cv_text
    )
    
    if generated_files:
        print("Generated files:")
        for f in generated_files:
            print(f"  - {f}")
    else:
        print("No files were generated.")
        sys.exit(1)


if __name__ == "__main__":
    main()
