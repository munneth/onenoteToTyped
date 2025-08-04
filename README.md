# OneNote InkML Converter

A Python toolkit to fetch OneNote pages with ink data and convert them to various formats.

## 📁 Files

- **`onenote_converter.py`** - **NEW!** Interactive converter with notebook/section/page selection and automatic PDF conversion
- **`fetchNote.py`** - Fetch OneNote pages with InkML data from Microsoft Graph API
- **`xml_converter.py`** - Convert OneNote InkML to formatted XML
- **`inkml_to_pdf.py`** - Convert InkML data to PDF with rendered ink strokes

## 🚀 Quick Start

### 1. Setup Azure App Registration

1. Go to [Azure Portal](https://portal.azure.com)
2. Create a new App Registration
3. Add platform: "Mobile and desktop applications"
4. Add redirect URI: `http://localhost:8080`
5. Add API permissions: `Notes.Read`, `User.Read`
6. Copy the Client ID

### 2. Install Dependencies

```bash
pip install -r requirements.txt
```

### 3. Configure and Run

1. **Create `.env` file** with your Azure Client ID:
   ```bash
   AZURE_CLIENT_ID=your-azure-client-id
   AZURE_TENANT=common
   REDIRECT_URI=http://localhost:8080
   ```

2. **Run the interactive converter:**
   ```bash
   python onenote_converter.py
   ```
   - Authenticates with Microsoft Graph API
   - Shows interactive menu to select notebook, section, and page
   - Automatically converts to PDF

### 4. Alternative Manual Process

If you prefer the manual step-by-step process:

1. **Fetch OneNote data:**
   ```bash
   python fetchNote.py
   ```
2. **Convert to XML:**
   ```bash
   python xml_converter.py onenote_page_with_inkml.html
   ```
3. **Convert to PDF:**
   ```bash
   python inkml_to_pdf.py
   ```

## 📋 Usage

### Interactive Converter (Recommended)
```bash
python onenote_converter.py
```
- Authenticates with Microsoft Graph API
- Shows interactive menu to browse and select:
  - Notebook
  - Section within the notebook
  - Page within the section
- Automatically fetches page content with InkML
- Converts to PDF with rendered ink strokes
- Saves both HTML and PDF files

### Manual Process

#### Fetch OneNote Page
```bash
python fetchNote.py
```
- Authenticates with Microsoft Graph API
- Downloads OneNote page with InkML data
- Saves as `onenote_page_with_inkml.html`

#### Convert to XML
```bash
python xml_converter.py [input_file]
```
- Extracts InkML from OneNote file
- Formats XML with proper indentation
- Saves as `inkml_formatted.xml`

#### Convert to PDF
```bash
python inkml_to_pdf.py
```
- Renders ink strokes as vector graphics
- Preserves original colors and stroke properties
- Saves as `ink_strokes.pdf`

## 🔧 Configuration

### Azure App Registration Requirements
- **Platform**: Mobile and desktop applications
- **Redirect URI**: `http://localhost:8080`
- **Supported accounts**: Personal Microsoft accounts
- **API permissions**: `Notes.Read`, `User.Read`

### Script Configuration
Create a `.env` file with your configuration:
```bash
# Azure App Registration Configuration
AZURE_CLIENT_ID=your-azure-client-id
AZURE_TENANT=common
REDIRECT_URI=http://localhost:8080
```

**Note:** The interactive converter (`onenote_converter.py`) doesn't require `ONENOTE_PAGE_ID` as it allows you to browse and select pages interactively.

## 📊 Output Files

- `onenote_page_with_inkml.html` - Raw OneNote page with InkML
- `inkml_formatted.xml` - Clean, formatted InkML XML
- `ink_strokes.pdf` - PDF with rendered ink strokes

## 🎯 Features

- ✅ **Interactive notebook/section/page selection**
- ✅ Personal Microsoft account support
- ✅ Automatic authentication flow
- ✅ InkML data extraction
- ✅ XML formatting and validation
- ✅ PDF rendering with original colors
- ✅ Coordinate normalization and scaling
- ✅ **One-command conversion from OneNote to PDF**

## 🔍 Troubleshooting

### Authentication Issues
- Ensure Azure App Registration is configured as "Public client"
- Check redirect URI matches exactly
- Verify API permissions are granted

### API Errors
- **20280**: Transient error - retry in a few minutes
- **40001**: Token expired - re-authenticate
- **404**: Page not found - check PAGE_ID

## 📝 License

MIT License - feel free to use and modify as needed. 