# Contract Data Extractor

A Jupyter notebook that uses Azure OpenAI GPT-4 to automatically extract structured data from vendor contracts (PDFs) and export the results to Excel and Word.

---

## What It Does

1. **Reads PDF contracts** from a specified folder
2. **Sends contract text to GPT-4** via Azure OpenAI, asking 15 structured questions per contract
3. **Extracts key fields** into a structured DataFrame
4. **Exports results** to Excel (`summary_output.xlsx`) and Word (`output_word.docx`)
5. **Optionally splits** product/service details into a separate breakdown (`Product_Details.xlsx`)

---

## Extracted Fields

| Field | Description |
|-------|-------------|
| `Contract_ID` | Adobe contract number |
| `Vendor_Name` | Vendor / supplier name |
| `Start_Date` | Contract start date |
| `End_Date` | Contract end date |
| `Product/Services` | List of products/services, quantities, and prices |
| `Total_Contract_Value` | Total contract value |
| `Renewal_Terms` | Auto-renewal or manual renewal terms |
| `Payment_Terms` | Payment schedule and amounts |
| `Price_Protection` | Future price increase protections |
| `Fee_Credits` | Credits for downtime or SLA breaches |
| `Termination_Terms` | Termination clauses and notice periods |
| `Warranty_Terms` | Warranty coverage details |
| `Support/SLA` | Service level agreements and uptime guarantees |
| `Audit` | Audit rights and provisions |
| `POC` | Points of contact (vendor and internal) with emails |

---

## Setup

### 1. Install dependencies

```bash
pip install -r requirements.txt
```

### 2. Configure your Azure OpenAI credentials

Copy the example config and fill in your values:

```bash
cp config.ini.example config.ini
```

Edit `config.ini`:

```ini
[DEFAULT]
API_KEY = your_azure_openai_api_key_here
```

> `config.ini` is in `.gitignore` and will never be committed.

### 3. Set your Azure OpenAI resource details

In the notebook, update these values to match your Azure OpenAI deployment:

```python
openai.api_base = "https://<YOUR_AZURE_OPENAI_RESOURCE>.openai.azure.com"
engine = "<YOUR_DEPLOYMENT_NAME>"   # your GPT-4 deployment name
```

### 4. Set your contracts folder path

```python
folder_path = '/path/to/your/contracts/folder'
```

---

## Usage

1. Place your contract PDF(s) in the folder specified by `folder_path`
2. Open `Contract_Extraction_GPT4.ipynb` in Jupyter
3. Run all cells
4. For contracts over 12 pages, you will be prompted to select a page range (due to token limits)
5. Results are saved to:
   - `summary_output.xlsx` — main extraction output
   - `output_word.docx` — Word version of the summary
   - `Product_Details.xlsx` — detailed product/service breakdown (optional last section)

---

## Notes

- The notebook uses `gpt-4-32k` with a 32k token context window. Contracts over ~25 pages may need to be split into ranges.
- A `time.sleep(10)` delay is included between API calls to avoid rate limit errors. Increase it if you hit rate limits.
- The API key is loaded from `config.ini` — never hardcode it in the notebook.

---

## Repository Structure

```
contract-data-extractor/
├── Contract_Extraction_GPT4.ipynb   # Main notebook
├── config.ini.example               # API key template (copy to config.ini)
├── requirements.txt                 # Python dependencies
├── README.md
├── LICENSE
└── .gitignore
```

---

## License

MIT License — see [LICENSE](LICENSE) for details.
