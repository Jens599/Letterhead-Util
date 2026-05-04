# Letterhead Util

A comprehensive utility for creating and integrating letterheads into documents. This tool supports multiple input formats including HTML templates and images.

## Features

- **Multiple Input Formats**: Support for HTML templates and images (PNG, JPG, etc.)
- **Document Generation**: Generate documents from predefined templates
- **Letterhead Integration**: Merge letterheads with DOCX documents to create professional PDFs
- **Interactive ROI Selection**: GUI tool for selecting content areas on image letterheads
- **Batch Processing**: Process multiple documents (coming soon)

## Installation

### Prerequisites

- Python 3.13 or higher
- uv package manager

### Setup

```bash
# Clone the repository
git clone <repository-url>
cd Letterhead-Util

# Install dependencies and create virtual environment
uv sync

# Activate the virtual environment
.venv\Scripts\activate  # On Windows
source .venv/bin/activate  # On Linux/macOS
```

## Usage

### Basic Commands

#### Generate Documents
```bash
# Generate a service charter document
letterhead-util generate --template service_charter --output document.docx
```

#### Integrate Letterheads
```bash
# Using HTML template
letterhead-util integrate --html letterhead.html --docx document.docx --output result.pdf

# Using image file
letterhead-util integrate --image letterhead.png --docx document.docx --output result.pdf
```

#### Select Content Area
```bash
# Open GUI to select content area on an image
letterhead-util select-roi letterhead.png
```

### Advanced Usage

#### Content Area Selection

For image-based letterheads, use the ROI selector to define where document content should be placed:

```bash
letterhead-util select-roi letterhead.png --output roi_coordinates.json
```

This opens an interactive GUI where you can:
- Click and drag to select the content area
- See real-time preview of your selection
- Save coordinates for reuse

## Command Reference

### Global Options
- `--help, -h`: Show help message

### Subcommands

#### `integrate`
Merge a letterhead with a DOCX document to create a final PDF.

**Arguments:**
- `--html PATH`: Path to HTML letterhead template
- `--image PATH`: Path to image letterhead (PNG, JPG, etc.)
- `--af PATH`: Path to Affinity Designer file (.afdesign/.af)
- `--docx PATH`: Path to input DOCX file (required)
- `--output PATH`: Path to output PDF file (required)
- `--preview`: Show preview before generating final PDF (coming soon)

#### `generate`
Generate documents from predefined templates.

**Arguments:**
- `--template TYPE`: Template type (service_charter, business_letter, invoice)
- `--data PATH`: JSON file with template data (optional)
- `--output PATH`: Path to output DOCX file (required)
- `--format FORMAT`: Output format (docx, pdf)


#### `select-roi`
Select content area on an image for letterhead integration.

**Arguments:**
- `image`: Path to image file (required)
- `--output PATH`: Save ROI coordinates to file

#### `batch`
Process multiple documents in batch mode (coming soon).

**Arguments:**
- `--config PATH`: JSON configuration file for batch processing
- `--output-dir PATH`: Directory for output files
- `--parallel NUMBER`: Number of parallel processes

## Templates

### Service Charter
Generates a professional service charter document with:
- Company information
- Introduction and objectives
- Working areas and processes
- Fee structure tables
- Team member listings

### Business Letter (Coming Soon)
Standard business letter template with:
- Letterhead integration
- Date and recipient fields
- Professional formatting

### Invoice (Coming Soon)
Invoice template with:
- Itemized billing
- Tax calculations
- Payment terms

## File Formats

### Supported Input Formats

#### HTML Templates
- Standard HTML with CSS
- Tailwind CSS classes supported
- Content area detection

#### Images
- PNG, JPG, JPEG, GIF, BMP, TIFF
- Automatic resizing to A4 dimensions
- Interactive content area selection


### Output Formats
- PDF (primary)
- DOCX (for templates)
- PNG, JPG (for conversions)

## Dependencies

### Python Packages
- `python-docx>=1.1.0` - DOCX file manipulation
- `Pillow>=10.0.0` - Image processing
- `beautifulsoup4>=4.12.0` - HTML parsing
- `pypdf>=3.17.0` - PDF manipulation

### System Dependencies
- **Optional**: LibreOffice - For DOCX to PDF conversion
- **Optional**: WeasyPrint - For HTML to PDF conversion

## Development

### Project Structure
```
letterhead_util/
├── __init__.py          # Package initialization
├── __main__.py          # Module entry point
├── main.py              # Main CLI interface
├── generate.py          # Document generation
├── integrate_letterhead_cli.py  # Letterhead integration
└── image_roi_selector.py # ROI selection GUI
```

### Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Add tests if applicable
5. Submit a pull request

### Running Tests

```bash
# Run all tests
pytest

# Run with coverage
pytest --cov=letterhead_util
```

### Code Formatting

```bash
# Format code
black letterhead_util/

# Check for issues
flake8 letterhead_util/
mypy letterhead_util/
```

## Troubleshooting

### Common Issues


#### "ModuleNotFoundError: No module named 'bs4'"
- Run `uv sync` to install all dependencies
- Ensure the virtual environment is activated

#### Import errors
- Make sure you're using the virtual environment
- Run `uv sync` to reinstall dependencies

### Getting Help

1. Check the troubleshooting section above
2. Use `--help` with any command for detailed usage
3. Review the examples in this README
4. Check the project issues for known problems

## License

[Add your license information here]

## Changelog

### v0.1.0
- Initial release
- Basic letterhead integration functionality
- Support for HTML and image letterheads
- Document generation templates
- ROI selection GUI
- Enhanced CLI with subcommands