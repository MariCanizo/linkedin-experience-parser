# LinkedIn Experience Parser

A Python script that extracts work experience information from saved LinkedIn profile HTML files and exports it to an Excel (.xlsx) file.

## Features

- Parses LinkedIn profile HTML files (saved manually from LinkedIn)
- Extracts work experience: Company, Job Title, Start Period, End Period, Description
- Exports structured data to Excel (.xlsx) format
- Handles multiple roles at the same company
- Handles different LinkedIn profile formats

## Requirements

- Python 3.6+
- Dependencies listed in `requirements.txt`

## Installation

1. Clone this repository or download the script
2. Install dependencies:

```bash
pip install -r requirements.txt
```

## Usage

### Basic Usage

```bash
python linkedin_experience_parser.py <path_to_html_file> [output_file.xlsx]
```

### Examples

```bash
# Parse profile.html and save to experience.xlsx (default)
python linkedin_experience_parser.py profile.html

# Parse profile.html and save to custom output file
python linkedin_experience_parser.py profile.html candidate_experience.xlsx

# Parse file from any location
python linkedin_experience_parser.py /path/to/profile.html output.xlsx
```

### Output

The script generates an Excel file with the following columns:
- **Company**: Company name
- **Job Title**: Position title
- **Start Period**: Start date (e.g., "Feb 2025", "Jun 2018")
- **End Period**: End date (e.g., "Present", "Oct 2019")
- **Description**: Job description/location (if available)

## How to Get LinkedIn Profile HTML

1. Open the LinkedIn profile in your browser
2. Right-click on the page → "Save As" or "Save Page"
3. Save as "Web Page, Complete" or "HTML Only"
4. Use the saved HTML file with this script

## Notes

- This script processes **locally saved HTML files** - it does not scrape LinkedIn directly
- The script uses heuristics to parse the Experience section and may need adjustments for different LinkedIn HTML structures
- Always ensure you have permission to process candidate profile data and comply with privacy regulations

## License

MIT License - feel free to use and modify as needed.
