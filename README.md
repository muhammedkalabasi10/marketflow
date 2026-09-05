# MarketFlow — Trendyol Product Exporter

![Python](https://img.shields.io/badge/Python-3.9%2B-3776AB?logo=python&logoColor=white)
![Interface](https://img.shields.io/badge/Interface-Tkinter-2C5E8A)
![Output](https://img.shields.io/badge/Output-Excel-217346?logo=microsoftexcel&logoColor=white)

MarketFlow is a desktop data-extraction tool that collects product information from public Trendyol product pages and writes it into a Trendyol bulk-upload Excel template.

It supports both individual product URLs and TXT files containing multiple URLs, making it useful for preparing structured product data without manual copy-and-paste work or direct API access.

## Key Features

- Modern English desktop interface built with Tkinter and `ttk`
- Single-URL and multi-URL TXT input modes
- Product, colour, size, image, price and attribute extraction
- In-stock and optional out-of-stock variant handling
- Automatic model-code detection with a manual confirmation dialog
- Automatic stock-code and barcode generation
- Excel dropdown validation and optional close-match handling
- Template-driven optional field defaults
- Preserves the source workbook's formatting and worksheet structure
- Progress indicator, activity log and clear error messages
- Retry handling for temporary connection and HTTP failures
- Optional terminal workflow through `--console`

## How It Works

1. The user provides one Trendyol product URL or a TXT file containing multiple URLs.
2. MarketFlow reads the public product-page data and extracts the available variants.
3. The user selects an official Trendyol bulk-upload Excel template.
4. The application maps the extracted data to the template's columns and validation options.
5. A new workbook is saved without overwriting the original template by default.

## Extracted Data

Depending on the information available on the product page and in the selected Excel template, MarketFlow can process:

- Product title and description
- Brand and category information
- Colour and web-colour values
- Size variants and availability
- Product images
- Selling and original prices
- Tax information
- Gender and product attributes
- Model, stock and barcode values

## Requirements

- Python 3.9 or newer is recommended
- Internet connection
- Tkinter support
- An official Trendyol bulk-upload `.xlsx` template
- `openpyxl`

Tkinter is included with most standard Python installations on Windows and macOS. On some Linux distributions, it must be installed separately.

## Installation

Place the Python file and this README in the same folder, then install the required package:

```bash
python -m pip install --upgrade pip
python -m pip install openpyxl
```

Using a virtual environment is recommended:

```bash
python -m venv .venv
```

Activate it on Windows:

```powershell
.venv\Scripts\activate
```

Activate it on macOS or Linux:

```bash
source .venv/bin/activate
```

Then install the dependency:

```bash
python -m pip install openpyxl
```

## Running the Application

Launch the graphical interface:

```bash
python "marketflow_fixed(2).py"
```

The file can also be run directly from Spyder, PyCharm or VS Code.

To use the terminal workflow instead:

```bash
python "marketflow_fixed(2).py" --console
```

## Using the Graphical Interface

### 1. Select a product source

Choose one of the following modes:

- **Single product URL:** Processes one Trendyol product page.
- **TXT URL list:** Processes multiple URLs listed in a text file.

### 2. Select the Excel files

- Choose the Trendyol `.xlsx` template to populate.
- Choose an output filename or output folder.
- If no output is specified, MarketFlow creates a file ending in `_exported.xlsx`.

### 3. Configure export settings

The interface provides the following options:

| Setting | Purpose | Default |
| --- | --- | ---: |
| Dispatch time | Dispatch period written to the template | 2 days |
| Model-code prefix | Prefix used when generating model codes | `dv` |
| Stock per row | Stock quantity assigned to each variant | 20 |
| Package volume | Desi value written to the template | 0.5 |
| Special consumption tax | ÖTV value written to the template | 0 |
| Include out-of-stock sizes | Keeps unavailable variants when enabled | Disabled |
| Close Excel matches | Uses the closest valid dropdown value when enabled | Disabled |

Optional Excel fields are loaded from the selected template. Values entered in this section are used only when the product page does not provide a value.

### 4. Export

Select **Export to Excel**. The activity panel shows each processed URL, detected product information, generated row count, warnings and the final output path.

## TXT Input Format

Add one Trendyol product URL per line:

```text
https://www.trendyol.com/brand/product-name-p-123456789
https://www.trendyol.com/brand/product-name-p-987654321
```

Blank lines and lines beginning with `#` are ignored. Repeated product IDs are automatically removed.

> **Important:** MarketFlow does not automatically discover other colours. Add a separate URL for every colour that should appear in the Excel output.

## Code Generation Convention

The default generated values follow this structure:

```text
Model code: prefix + brand + model
Stock code: model code + colour abbreviation + size
Barcode: same generated value as the stock code
```

Example:

```text
Model code: dvdemox100
Stock code: dvdemox100siym
```

Generated barcode values follow this project's internal convention and are not official GS1/EAN identifiers. Confirm the current marketplace requirements before using them in production listings.

## Excel Template Compatibility

The application expects a Trendyol template containing a product-list worksheet such as:

```text
Ürünlerinizi Burada Listeleyin
```

It also reads the template's product-option lookup worksheet when available. Do not rename or remove the original template worksheets, headers, dropdown values or hidden lookup data.

## Troubleshooting

| Problem | Recommended action |
| --- | --- |
| `No module named openpyxl` | Run `python -m pip install openpyxl` in the same Python environment used to launch the program. |
| `Tkinter is unavailable` | Reinstall Python with Tcl/Tk support, or install your distribution's `python3-tk` package. |
| No Trendyol product data was found | Confirm that the URL is public and opens normally in a browser. The page structure or bot protection may also have changed. |
| Target worksheet was not found | Use an official, unmodified Trendyol bulk-upload template. |
| Excel file could not be saved | Close the output workbook in Excel and confirm that the selected folder is writable. |
| Model Code Required dialog appears | Confirm the suggested code or enter the product's actual model code. |
| Some Excel cells remain blank | The scraped value may not exist in the template's allowed dropdown options. Review the activity log and optional field defaults. |

## Privacy and Data Handling

- No Trendyol username, password or API key is required.
- No account credentials are stored.
- Product URLs are fetched only when supplied by the user.
- Excel files are processed and saved locally on the user's computer.
- The application does not use a database or external analytics service.

## Limitations

- The parser depends on Trendyol's public page structure and may require maintenance if the website changes.
- Results depend on the data exposed on each supplied product page.
- Every colour must be represented by its own URL.
- The application is designed around Trendyol's Turkish bulk-upload template structure.
- Users are responsible for verifying exported data before marketplace upload and for complying with applicable website terms and marketplace rules.

## Technology Stack

- **Python** — application and parsing logic
- **Tkinter / ttk** — desktop user interface
- **openpyxl** — Excel reading, validation, formatting and writing
- **urllib** — public webpage retrieval
- **JSON / JSON-LD parsing** — structured product-data extraction

## Project Structure

```text
.
├── marketflow_fixed(2).py
└── README.md
```

## Disclaimer

This project is an independent productivity tool and is not affiliated with, endorsed by or maintained by Trendyol. Website structures and marketplace requirements can change; always review the generated workbook before uploading it.
