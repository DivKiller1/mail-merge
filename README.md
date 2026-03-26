# Mail Merge Tool

A versatile web application and CLI tool for performing mail merges with document and media processing capabilities.

## Features
- **Mail Merge**: Generate personalized documents from Excel/CSV data and Word/Text templates.
- **File Conversion**: Convert documents between various formats (PDF, DOCX, TXT).
- **Media Processing**: Video compression and conversion utilities.
- **Web Interface**: Modern, user-friendly UI for managing merge tasks.

## Setup

### Prerequisites
- Python 3.10+
- `pip`

### Installation
1. Clone the repository:
   ```bash
   git clone <repository-url>
   cd MAIL_MERGE
   ```
2. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```

### Running the App
Start the Flask web server:
```bash
python app.py
```
The application will be available at `http://localhost:5000`.

## Directory Structure
- `app.py`: Main Flask application.
- `mail_merge.py`: Core mail merge logic.
- `utils/`: Helper scripts for file and video processing.
- `static/` & `templates/`: Frontend assets and web templates.
- `uploads/`: Temporary storage for uploaded files.
- `outputs/`: Generated documents and media.
