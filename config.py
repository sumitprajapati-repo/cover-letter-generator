"""
Configuration file for Cover Letter Generator

Set your API keys, paths, and user profile here.
You can also use environment variables for sensitive data.
"""

import os
from typing import Dict, Any


class Config:
    """Configuration class for the Cover Letter Generator application."""
    
    # ============================================================================
    # GOOGLE SHEETS API CONFIGURATION
    # ============================================================================
    
    # Path to your Google service account credentials JSON file
    # Download this from Google Cloud Console:
    # 1. Go to https://console.cloud.google.com/
    # 2. Create a project or select existing
    # 3. Enable Google Sheets API and Google Drive API
    # 4. Go to Credentials > Create Credentials > Service Account
    # 5. Download the JSON key file
    GOOGLE_CREDENTIALS_PATH = os.getenv(
        'GOOGLE_CREDENTIALS_PATH', 
        'credentials/google_credentials.json'
    )
    
    # ============================================================================
    # KIMI / MOONSHOT AI API CONFIGURATION (OpenAI-Compatible)
    # ============================================================================
    
    # Your Kimi / Moonshot AI API key
    # Get it from: https://platform.moonshot.cn/
    KIMI_API_KEY = os.getenv('KIMI_API_KEY', os.getenv('OPENAI_API_KEY', 'your-kimi-api-key-here'))
    
    # Kimi API base URL (OpenAI-compatible endpoint)
    KIMI_BASE_URL = os.getenv('KIMI_BASE_URL', 'https://api.moonshot.cn/v1')
    
    # Kimi model to use for generating cover letters
    # Options: kimi-coding/k2p5, kimi-k2.5, kimi-latest
    KIMI_MODEL = os.getenv('KIMI_MODEL', 'kimi-coding/k2p5')
    
    # ============================================================================
    # CV / RESUME CONFIGURATION
    # ============================================================================
    
    # Path to your CV/Resume PDF file
    CV_PDF_PATH = os.getenv('CV_PDF_PATH', 'cv.pdf')
    
    # Path to your CV/Resume text file (alternative to PDF)
    CV_TEXT_PATH = os.getenv('CV_TEXT_PATH', 'sumit_cv_summary.txt')
    
    # ============================================================================
    # APPLICATION SETTINGS
    # ============================================================================
    
    # Directory containing cover letter templates
    TEMPLATES_DIR = os.getenv('TEMPLATES_DIR', 'templates')
    
    # Default output directory
    OUTPUT_DIR = os.getenv('OUTPUT_DIR', 'output')
    
    # Default output format: 'docx' or 'txt'
    DEFAULT_FORMAT = os.getenv('DEFAULT_FORMAT', 'docx')
    
    # ============================================================================
    # USER PROFILE
    # ============================================================================
    # This information is used to personalize your cover letters
    # Fill in your details below or load from CV PDF
    
    USER_PROFILE: Dict[str, Any] = {
        # Personal Information
        "name": "Sumit Prajapati",
        "email": "mail.sumitprajapati@gmail.com",
        "phone": "+4915757310461",
        "linkedin": "linkedin.com/in/sumit-prajapati",
        "portfolio": "",
        "location": "Tübingen, Germany",
        
        # Professional Summary
        "current_role": "Senior Engineering Manager",
        "years_experience": "10+ years",
        "industry": "Technology / Healthcare / Cloud Platforms",
        
        # Key Skills (comma-separated or list)
        "key_skills": """
- Team Leadership & People Management (20+ reports)
- Cloud Architecture & DevOps (AWS, Azure, Docker, Kubernetes)
- Software Architecture & Microservices
- Data Engineering & ETL Pipelines
- Agile/Scrum methodologies
- Node.js, TypeScript, Java, React
- MongoDB, PostgreSQL, Snowflake, ElasticSearch
- CI/CD, Infrastructure as Code
- Security & HIPAA Compliance
""",
        
        # Notable Achievements
        "achievements": """
- Led migration to AWS reducing infrastructure costs by 30%
- Designed ETL pipelines processing 1M+ records daily with 99.9% accuracy
- Improved delivery velocity by 40% and reduced deployment failures by 60%
- Achieved 99.95% uptime SLA across distributed services
- Scaled and managed teams of 15-20+ engineers
""",
        
        # Education Background
        "education": """
- BScIT (Bachelor of Science in Information Technology), Sikkim Manipal University, 2010-2014
- AWS Certified Solutions Architect
- Data Engineering Foundations
- Generative AI Mastermind
""",
        
        # Career Objective/Summary (optional)
        "career_summary": """
Senior Engineering Manager with 10+ years in software engineering and 3+ years in people leadership.
Experienced in leading distributed teams, scaling cloud-native platforms, and driving technical strategy
in regulated, data-heavy environments. Looking for opportunities to lead technical initiatives and
drive innovation in cloud platform engineering.
""",
        
        # Soft Skills & Personal Qualities
        "soft_skills": """
- Technical Leadership
- Cross-functional Collaboration
- Stakeholder Communication
- Mentoring & Coaching
- Problem-solving
- Agile methodologies
""",
        
        # Tools & Technologies (for tech roles)
        "tools_technologies": """
- AWS (EC2, S3, RDS, Lambda, EKS, Kinesis, SQS, EMR, Fargate)
- Azure DevOps
- Docker, Kubernetes, Terraform
- Node.js, TypeScript, Java, React, ASP.NET
- MongoDB, DocumentDB, MySQL, DynamoDB, ElasticSearch, Snowflake
- Redis, Memcached
- Git, CI/CD, Jenkins
""",
    }
    
    # ============================================================================
    # VALIDATION
    # ============================================================================
    
    @classmethod
    def validate(cls) -> None:
        """
        Validate the configuration settings.
        Raises ValueError if required settings are missing or invalid.
        """
        errors = []
        
        # Check Google credentials path
        if not cls.GOOGLE_CREDENTIALS_PATH or cls.GOOGLE_CREDENTIALS_PATH == 'credentials/google_credentials.json':
            if not os.path.exists(cls.GOOGLE_CREDENTIALS_PATH):
                errors.append(
                    "GOOGLE_CREDENTIALS_PATH is not set or file does not exist. "
                    "Please set your Google service account credentials path."
                )
        
        # Check Kimi API key
        if not cls.KIMI_API_KEY or cls.KIMI_API_KEY == 'your-kimi-api-key-here':
            errors.append(
                "KIMI_API_KEY is not set. Please set your Kimi/Moonshot API key "
                "in the environment variable or config.py"
            )
        
        # Check user profile
        if cls.USER_PROFILE.get('name') == 'Your Full Name':
            print("⚠ Warning: You haven't customized your user profile in config.py")
            print("  The generated cover letters will use placeholder information.")
            print("  Please update config.py with your actual details for best results.")
            print("  Or provide a CV PDF to auto-populate your profile.\n")
        
        if errors:
            raise ValueError("\n".join(errors))
    
    @classmethod
    def get_user_profile(cls) -> Dict[str, Any]:
        """Get the user profile dictionary."""
        return cls.USER_PROFILE
    
    @classmethod
    def update_user_profile(cls, profile: Dict[str, Any]) -> None:
        """Update the user profile."""
        cls.USER_PROFILE.update(profile)
    
    @classmethod
    def load_profile_from_cv(cls, cv_text: str) -> Dict[str, Any]:
        """
        Parse CV text and update the user profile.
        
        Args:
            cv_text: Extracted text from CV PDF or text file
            
        Returns:
            Updated user profile dictionary
        """
        # Store the full CV text for reference
        cls.USER_PROFILE['cv_full_text'] = cv_text
        return cls.USER_PROFILE
