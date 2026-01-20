# Gamma Theme Uploader

Automate uploading custom themes to [Gamma.app](https://gamma.app) from DOCX or PPTX files.

## Features

- **URL to Image Converter** (`url_to_image.py`): Scans a `.docx` file for image URLs, downloads the images, and embeds them directly in the document.
- **Theme Uploader** (`upload_theme_to_gamma.py`): Converts `.docx` to `.pptx` and uploads it to Gamma as a custom theme using browser automation.

## Installation

```bash
# Clone the repo
git clone https://github.com/YOUR_USERNAME/gamma-theme-uploader.git
cd gamma-theme-uploader

# Create virtual environment
python3 -m venv venv
source venv/bin/activate

# Install dependencies
pip install -r requirements.txt

# Install Playwright browsers
playwright install chromium
```

## Usage

### 1. Convert URLs to Images (optional)

If your DOCX contains image URLs instead of embedded images:

```bash
python url_to_image.py input.docx output.docx
```

### 2. Upload Theme to Gamma

**Step 1:** Start Chrome with remote debugging:

```bash
/Applications/Google\ Chrome.app/Contents/MacOS/Google\ Chrome \
    --remote-debugging-port=9222 \
    --user-data-dir=/tmp/chrome-debug-profile
```

On Windows:
```cmd
"C:\Program Files\Google\Chrome\Application\chrome.exe" --remote-debugging-port=9222 --user-data-dir=%TEMP%\chrome-debug-profile
```

**Step 2:** Log into [gamma.app](https://gamma.app) in that Chrome window.

**Step 3:** Run the upload script:

```bash
python upload_theme_to_gamma.py your_file.docx
# or
python upload_theme_to_gamma.py your_file.pptx --name "My Custom Theme"
```

The script will:
1. Convert `.docx` to `.pptx` (if needed)
2. Navigate to Library → Themes → New Theme → Import File
3. Upload the file
4. Click "Save and finish"

## Options

```
upload_theme_to_gamma.py [-h] [--name NAME] [--port PORT] [--convert-only] input

positional arguments:
  input                 Input file (.docx or .pptx)

optional arguments:
  --name, -n            Theme name (default: filename)
  --port, -p            Chrome remote debugging port (default: 9222)
  --convert-only        Only convert docx to pptx, do not upload
```

## Requirements

- Python 3.10+
- Google Chrome
- Gamma.app account
