import os
import time
import warnings
import configparser

import pandas as pd
from PyPDF2 import PdfReader
from openai import AzureOpenAI
from docx import Document

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

config = configparser.ConfigParser()
config.read('config.ini')

client = AzureOpenAI(
    api_key=config['DEFAULT']['API_KEY'],
    api_version="2024-10-21",
    azure_endpoint="https://<YOUR_AZURE_OPENAI_RESOURCE>.openai.azure.com",
)

DEPLOYMENT = "<YOUR_DEPLOYMENT_NAME>"   # your gpt-4o deployment name
MODEL = "gpt-4o"
folder_path = '/path/to/your/contracts/folder'

# ---------------------------------------------------------------------------
# Read PDFs
# ---------------------------------------------------------------------------

warnings.filterwarnings("ignore")

pdf_files = [f for f in os.listdir(folder_path) if f.lower().endswith('.pdf')]
contract_list = []

for file in pdf_files:
    with open(os.path.join(folder_path, file), "rb") as f:
        reader = PdfReader(f)
        total_pages = len(reader.pages)
        content = 'File Name:' + file + '\n'

        if total_pages > 12:
            scan_option = input(
                f"The document {file} has {total_pages} pages. Do you want to scan it? (yes/no): "
            )
            if scan_option.lower() != 'yes':
                continue
            start_page = int(input("Enter the start page: "))
            end_page = int(input("Enter the end page: "))
        else:
            start_page, end_page = 1, total_pages

        for page_num in range(start_page, min(end_page, total_pages) + 1):
            page = reader.pages[page_num - 1]
            content += f'Page {page_num}: {page.extract_text()}\n'

    contract_list.append(content)

print(f"Number of contracts scanned: {len(contract_list)}")

# ---------------------------------------------------------------------------
# GPT-4o API call
# ---------------------------------------------------------------------------

columns = [
    'Contract_ID', 'Vendor_Name', 'Start_Date', 'End_Date',
    'Product/Services', 'Total_Contract_Value', 'Renewal_Terms',
    'Payment_Terms', 'Price_Protection', 'Fee_Credits',
    'Termination_Terms', 'Warranty_Terms', 'Support/SLA', 'Audit', 'POC',
]
df = pd.DataFrame(columns=columns)

questions = [
    "Contract ID/Adobe Contract Number in 1 word",
    "Vendor or Supplier Name/Information in just 2-3 words (Adobe is not the Vendor)?",
    "Start Date? (use consistent formatting)",
    "End Date? (use consistent formatting)",
    "List all Services/Features/Products (including any additional items), Quantities, and Prices in a consistent format",
    "Total Contract Value? (use consistent formatting)",
    "Renewal Terms?",
    "Payment Terms (with values) / Cost of service / Payment Period?",
    "Price Protection / Future Price Terms / Price Increase clauses?",
    "CBI / Fee Credits received in case of downtime?",
    "Termination Terms / Termination Clause and Termination of Convenience?",
    "Warranty Terms?",
    "Support / SLA (Service Level Agreement) / Uptime? (value with condition)",
    "Any Audit information?",
    "Points of Contact from Adobe and Vendor with email addresses",
]


def call_gpt(messages: list[dict]) -> str:
    response = client.chat.completions.create(
        model=DEPLOYMENT,
        messages=messages,
        max_tokens=4000,
        top_p=0.9,
        temperature=0.1,
    )
    return response.choices[0].message.content


for contract in contract_list:
    question_response = {}
    messages = [{"role": "system", "content": contract}]

    for question in questions:
        messages.append({"role": "user", "content": question})
        answer = call_gpt(messages)
        messages.append({"role": "assistant", "content": answer})
        question_response[question] = answer
        time.sleep(10)  # increase if you hit rate-limit errors

    df.loc[len(df)] = list(question_response.values())
    print(f"Processed {len(df)} contract(s)")

# ---------------------------------------------------------------------------
# Export to Excel
# ---------------------------------------------------------------------------

og_df = df
try:
    df_existing = pd.read_excel('output.xlsx')
except FileNotFoundError:
    df_existing = pd.DataFrame()

og_df = pd.concat([df_existing, og_df])
og_df.to_excel('summary_output.xlsx', index=False)
print("Saved: summary_output.xlsx")

# ---------------------------------------------------------------------------
# Export to Word
# ---------------------------------------------------------------------------

doc = Document()
for _, row in df.iterrows():
    for col, val in zip(df.columns, row):
        doc.add_paragraph(f'{col}:')
        doc.add_paragraph(str(val))
    doc.add_paragraph()

doc.save('output_word.docx')
print("Saved: output_word.docx")

# ---------------------------------------------------------------------------
# Product Details breakdown (run separately for one contract at a time)
# ---------------------------------------------------------------------------

def export_product_details():
    split_prompt = (
        "Split all the product/services column of the dataframe into: "
        "Product/Service (including any additional items), "
        "Quantity (blank if none), "
        "Annual/Monthly Fee/Price. "
        "Return the result in tabular format."
    )
    messages = [{"role": "system", "content": split_prompt}]
    messages.append({"role": "user", "content": og_df.to_json(orient="records")})
    response = call_gpt(messages)

    # Normalise separator to ';'
    messages2 = [{"role": "system", "content": "Instead of | use ; as the separator"}]
    messages2.append({"role": "user", "content": response})
    response2 = call_gpt(messages2)

    lines = response2.split('\n')
    data = [[val.strip() for val in line.split(';')] for line in lines]
    data = [row[1:] for row in data]  # remove leading empty element

    detail_df = pd.DataFrame(data[1:], columns=data[0])
    detail_df.to_excel('Product_Details.xlsx', index=False)
    print("Saved: Product_Details.xlsx")


# Uncomment the line below to generate the product-details breakdown.
# export_product_details()
