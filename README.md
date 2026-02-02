# Cover Letter Generator 🤖✍️

AI-powered cover letter generator that reads job listings from Google Sheets and creates personalized cover letters using Kimi K2.5 (Moonshot AI).

## Features

- 📊 **Google Sheets Integration**: Read job URLs directly from shared spreadsheets
- 🤖 **AI-Powered**: Uses Kimi K2.5 to generate personalized, tailored cover letters
- 📄 **Multiple Output Formats**: Export as Word documents (.docx) or text files (.txt)
- 📝 **CV Integration**: Automatically extracts and uses your CV content
- ⚡ **Batch Processing**: Generate cover letters for multiple jobs in one run
- 🔧 **Customizable Templates**: Professional templates for different styles

## Quick Start

### 1. Installation

```bash
# Clone the repository
git clone https://github.com/YOUR_USERNAME/cover-letter-generator.git
cd cover-letter-generator

# Create virtual environment
python3 -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate

# Install dependencies
pip3 install -r requirements.txt
```

### 2. Configuration

#### Set up Google Sheets API

1. Go to [Google Cloud Console](https://console.cloud.google.com/)
2. Create a new project or select existing
3. Enable **Google Sheets API** and **Google Drive API**:
   - Navigate to "APIs & Services" > "Library"
   - Search for and enable "Google Sheets API"
   - Search for and enable "Google Drive API"
4. Create service account credentials:
   - Go to "APIs & Services" > "Credentials"
   - Click "Create Credentials" > "Service Account"
   - Fill in the service account details
   - Create a key: Select **JSON** format
   - Download the JSON file
   - Save it as `credentials/google_credentials.json`

#### Set up Kimi API

1. Get your API key from [platform.moonshot.cn](https://platform.moonshot.cn/)
2. Set environment variable:
   ```bash
   export KIMI_API_KEY='your-api-key-here'
   ```

#### Configure Your Profile

Edit `config.py` and fill in your details:

```python
USER_PROFILE = {
    "name": "Your Full Name",
    "email": "your.email@example.com",
    "phone": "+49 ...",
    "linkedin": "linkedin.com/in/yourprofile",
    "current_role": "Your Job Title",
    "years_experience": "X years",
    "key_skills": """
- Skill 1
- Skill 2
""",
    # ... more fields
}
```

### 3. Create Your Google Sheet

Create a Google Sheet with job URLs in column A:

| Link |
|------|
| https://company1.com/jobs/... |
| https://company2.com/careers/... |
| ... |

**Important**: Share the sheet with your service account email (found in the JSON credentials file).

### 4. Run the Application

```bash
# Basic usage
python3 run.py --sheet-url "https://docs.google.com/spreadsheets/d/..."

# With CV PDF
python3 run.py \
  --sheet-url "YOUR_SHEET_URL" \
  --cv-pdf "your_cv.pdf"

# With all options
python3 run.py \
  --sheet-url "YOUR_SHEET_URL" \
  --cv-pdf "your_cv.pdf" \
  --template "professional.txt" \
  --format docx \
  --output "my_cover_letters"
```

## Command Line Options

| Option | Short | Description | Default |
|--------|-------|-------------|---------|
| `--sheet-url` | `-u` | Google Sheets URL (required) | - |
| `--cv-pdf` | `-c` | Path to CV PDF file | - |
| `--cv-text` | `-t` | Path to CV text file | - |
| `--template` | `-t` | Template file name | `default.txt` |
| `--format` | `-f` | Output format (`docx` or `txt`) | `docx` |
| `--output` | `-o` | Output directory | `output` |
| `--worksheet` | `-w` | Specific worksheet/tab name | First sheet |

## Project Structure

```
cover-letter-generator/
├── main.py                 # Main application logic
├── config.py              # Configuration and user profile
├── run.py                 # Easy-to-use runner script
├── requirements.txt       # Python dependencies
├── .env.example          # Environment variables template
├── example_profile.json  # Example user profile
├── credentials/          # Store Google credentials here
│   └── google_credentials.json
├── templates/            # Cover letter templates
│   ├── default.txt
│   ├── professional.txt
│   ├── modern.txt
│   └── traditional.txt
└── output/               # Generated cover letters
```

## Templates

| Template | Style | Best For |
|----------|-------|----------|
| `default.txt` | Basic structure | General use |
| `professional.txt` | Formal, polished | Corporate roles |
| `modern.txt` | Conversational | Startups, tech companies |
| `traditional.txt` | Classic format | Conservative industries |

## Environment Variables

You can set these instead of editing `config.py`:

| Variable | Description |
|----------|-------------|
| `KIMI_API_KEY` | Your Kimi/Moonshot AI API key |
| `KIMI_MODEL` | Model to use (default: kimi-coding/k2p5) |
| `GOOGLE_CREDENTIALS_PATH` | Path to Google credentials JSON |
| `TEMPLATES_DIR` | Templates directory path |
| `OUTPUT_DIR` | Default output directory |
| `DEFAULT_FORMAT` | Default output format |

## How It Works

1. **Read Google Sheet**: Extracts job URLs from your spreadsheet
2. **Fetch Job Details**: Visits each URL to get job descriptions
3. **Read CV**: Extracts text from your CV PDF
4. **Generate with AI**: Sends job details + CV to Kimi K2.5
5. **Create Documents**: Saves as Word docs with professional formatting

## Example Output

The app generates cover letters like:

```
Sumit Prajapati
Tübingen, Germany
mail.sumitprajapati@gmail.com

February 2, 2026

Dear Hiring Manager at [Company],

[AI-generated personalized content based on job description and your CV]

Sincerely,
Sumit Prajapati
```

## Cost Considerations

- **Google Sheets API**: Free tier (500 requests per 100 seconds)
- **Kimi API**: Costs depend on usage (typically ¥0.01-0.05 per cover letter)

## Troubleshooting

### "Authentication failed"
- Verify `google_credentials.json` is in `credentials/` folder
- Check Google Sheets API is enabled
- Ensure sheet is shared with service account email

### "KIMI_API_KEY not set"
- Set the environment variable: `export KIMI_API_KEY='...'`
- Or edit `config.py` directly

### "No jobs found"
- Check your Google Sheet has URLs in column A
- Verify the sheet is shared correctly

### PDF extraction fails
- Install additional dependency: `pip3 install pdfplumber`
- Or use `--cv-text` with a plain text file instead

## Requirements

- Python 3.8+
- Google Cloud project with Sheets API enabled
- Kimi/Moonshot AI API key
- CV in PDF or text format

## License

MIT License - feel free to use and modify as needed.

## Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Submit a pull request

## Support

For issues or questions:
- Check the troubleshooting section above
- Review code comments in `main.py` and `config.py`
- Open an issue on GitHub

---

Made with ❤️ to help job seekers save time and apply smarter.
