#!/usr/bin/env python3
"""
Cover Letter Generator - Simple Runner Script

A convenient script to generate cover letters from Google Sheets using Kimi K2.5 AI.

Usage:
    python run.py --sheet-url "https://docs.google.com/spreadsheets/d/..."
    
    python run.py --sheet-url "URL" --cv-pdf "my_cv.pdf" --output "my_letters"

Requirements:
    - Google Sheets API credentials (credentials/google_credentials.json)
    - Kimi/Moonshot AI API key (set as KIMI_API_KEY environment variable)
    - CV/Resume file (PDF or text) - optional but recommended

Setup:
    1. Install dependencies: pip install -r requirements.txt
    2. Set up Google credentials (see README.md)
    3. Set your Kimi API key: export KIMI_API_KEY="your-key"
    4. Run the script!
"""

import os
import sys
import argparse
from pathlib import Path

# Add current directory to path for imports
sys.path.insert(0, str(Path(__file__).parent))

from main import CoverLetterApp, load_user_profile, Config


def main():
    """Simple entry point for running the cover letter generator."""
    parser = argparse.ArgumentParser(
        description="Generate cover letters from Google Sheets using Kimi K2.5 AI",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Basic usage
  python run.py --sheet-url "https://docs.google.com/spreadsheets/d/..."
  
  # With CV PDF
  python run.py --sheet-url "URL" --cv-pdf "my_cv.pdf"
  
  # With custom output directory
  python run.py --sheet-url "URL" --output "my_cover_letters"
  
  # With specific template
  python run.py --sheet-url "URL" --template "professional.txt"
  
  # With CV text file instead of PDF
  python run.py --sheet-url "URL" --cv-text "my_cv.txt"
  
  # Full example
  python run.py \\
    --sheet-url "https://docs.google.com/spreadsheets/d/..." \\
    --cv-pdf "Sumit_Prajapati_CV.pdf" \\
    --template "professional.txt" \\
    --output "cover_letters_2024" \\
    --format docx
        """
    )
    
    parser.add_argument(
        '--sheet-url', '-u',
        required=True,
        help='Google Sheets URL containing job data (required)'
    )
    
    parser.add_argument(
        '--cv-pdf', '-c',
        default=os.getenv('CV_PDF_PATH', 'cv.pdf'),
        help='Path to your CV/Resume PDF file (default: cv.pdf or from CV_PDF_PATH env)'
    )
    
    parser.add_argument(
        '--cv-text', '-t',
        help='Path to your CV/Resume text file (alternative to PDF)'
    )
    
    parser.add_argument(
        '--template',
        default='default.txt',
        help='Template file to use (default: default.txt)'
    )
    
    parser.add_argument(
        '--format', '-f',
        choices=['docx', 'txt'],
        default='docx',
        help='Output format: docx or txt (default: docx)'
    )
    
    parser.add_argument(
        '--output', '-o',
        default='output',
        help='Output directory for generated cover letters (default: output)'
    )
    
    parser.add_argument(
        '--worksheet', '-w',
        help='Specific worksheet/tab name in the spreadsheet'
    )
    
    parser.add_argument(
        '--profile', '-p',
        help='Path to user profile JSON file (overrides config)'
    )
    
    args = parser.parse_args()
    
    # Print banner
    print("\n" + "="*70)
    print("  COVER LETTER GENERATOR")
    print("  Powered by Kimi K2.5 AI")
    print("="*70 + "\n")
    
    # Load configuration
    config = Config()
    
    # Override profile if provided
    if args.profile:
        print(f"Loading profile from: {args.profile}")
        config.USER_PROFILE = load_user_profile(args.profile)
    
    # Validate configuration
    try:
        config.validate()
    except ValueError as e:
        print(f"\n❌ Configuration Error:\n{e}\n")
        print("Please set the required environment variables or update config.py")
        print("\nRequired:")
        print("  - KIMI_API_KEY: Your Kimi/Moonshot AI API key")
        print("  - GOOGLE_CREDENTIALS_PATH: Path to Google service account JSON")
        sys.exit(1)
    
    # Check for CV file
    cv_path = None
    if args.cv_pdf and Path(args.cv_pdf).exists():
        cv_path = args.cv_pdf
        print(f"✓ CV PDF found: {cv_path}")
    elif args.cv_text and Path(args.cv_text).exists():
        cv_path = args.cv_text
        print(f"✓ CV text file found: {cv_path}")
    else:
        # Try default locations
        default_pdf = Path('cv.pdf')
        default_txt = Path('sumit_cv_summary.txt')
        
        if default_pdf.exists():
            cv_path = str(default_pdf)
            print(f"✓ Using default CV PDF: {cv_path}")
        elif default_txt.exists():
            cv_path = str(default_txt)
            print(f"✓ Using default CV text: {cv_path}")
        else:
            print("⚠ No CV file found. Using profile from config.py only.")
    
    # Run application
    app = CoverLetterApp(config)
    
    try:
        generated_files = app.run(
            sheet_url=args.sheet_url,
            template_name=args.template,
            output_format=args.format,
            output_dir=args.output,
            worksheet_name=args.worksheet,
            cv_pdf_path=args.cv_pdf if args.cv_pdf and Path(args.cv_pdf).exists() else None,
            cv_text_path=args.cv_text if args.cv_text and Path(args.cv_text).exists() else cv_path if cv_path and cv_path.endswith('.txt') else None
        )
        
        if generated_files:
            print("\n" + "="*70)
            print("  SUCCESS! Generated files:")
            print("="*70)
            for f in generated_files:
                print(f"  📄 {f}")
            print("="*70 + "\n")
            return 0
        else:
            print("\n❌ No files were generated.")
            return 1
            
    except Exception as e:
        print(f"\n❌ Error: {e}")
        import traceback
        traceback.print_exc()
        return 1


if __name__ == "__main__":
    sys.exit(main())
