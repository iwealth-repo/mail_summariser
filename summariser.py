import imaplib
import email
from email.header import decode_header
import os
import pandas as pd
import io
import re
import requests
import json
import fitz  # PyMuPDF
from docx import Document

# --- CONFIGURATION ---
EMAIL = "manish@iwealthindia.com"
PASSWORD = "iwealth*8383"
IMAP_SERVER = "mail.iwealthindia.com"
SENDER_OF_INTEREST = "chinmay@iwealthindia.com"
SUMMARIES_DIR = "summaries"
OLLAMA_MODEL = "tinyllama"
OLLAMA_API_URL = "http://localhost:11434/api/generate"

def sanitize_filename(filename):
    """Removes invalid characters from a string for file/folder naming."""
    if not filename: return "no_subject"
    try:
        decoded_parts = decode_header(filename)
        decoded_filename = ""
        for part, charset in decoded_parts:
            decoded_filename += part.decode(charset or 'utf-8', errors='ignore') if isinstance(part, bytes) else part
        filename = decoded_filename
    except Exception: pass
    sanitized = re.sub(r'[\\/*?:"<>|]', "_", filename).replace('\r', '').replace('\n', '').strip()
    return (sanitized[:100]) if len(sanitized) > 100 else sanitized

def get_summary_from_llm(prompt_content):
    """
    Sends the prompt to Ollama and asks for a summary AND the primary company name.
    """
    print("  -> Sending prompt to LLM for analysis...")
    system_prompt = """
    You are an expert financial analyst. Analyze the provided email content (body, tables, attachments).
    Your task is to:
    1. Identify the single, primary company or entity this email is about.
    2. Write a concise summary of the key activities, transactions, and data points.
    
    Provide your response as a single, clean JSON object with two keys:
    - "primary_company_name": A string containing the name of the main company.
    - "summary_data": An object containing the detailed summary with keys like "key_activity", "client_info", "key_data_points", and "action_items".
    """
    
    full_prompt = f"{system_prompt}\n\nHere is the email content:\n\n{prompt_content}"

    try:
        payload = {"model": OLLAMA_MODEL, "prompt": full_prompt, "stream": False, "format": "json"}
        response = requests.post(OLLAMA_API_URL, json=payload, timeout=300)
        response.raise_for_status()
        
        response_json = response.json()
        llm_output_str = response_json.get("response", "{}")
        
        llm_data = json.loads(llm_output_str)
        print(f"  -> LLM identified company: {llm_data.get('primary_company_name')}")
        return llm_data
        
    except requests.exceptions.ConnectionError:
        print("\n❌ ERROR: Could not connect to Ollama. Is it running?")
        return None
    except Exception as e:
        print(f"❌ An error occurred during LLM communication: {e}")
        return None

def save_summary_to_docx(summary_json, docx_path):
    """Saves the structured summary data into a .docx file."""
    try:
        doc = Document()
        summary_data = summary_json.get("summary_data", {})
        
        doc.add_heading(f"Summary for: {summary_json.get('primary_company_name', 'N/A')}", level=1)
        
        def add_content(heading, content):
            if content:
                doc.add_heading(heading, level=2)
                if isinstance(content, str): doc.add_paragraph(content)
                elif isinstance(content, list):
                    for item in content:
                        doc.add_paragraph(str(item), style='List Bullet')
                doc.add_paragraph()

        add_content("Key Activity", summary_data.get("key_activity"))
        add_content("Client Information", summary_data.get("client_info"))
        add_content("Key Data Points", summary_data.get("key_data_points"))
        add_content("Action Items", summary_data.get("action_items"))
        
        os.makedirs(os.path.dirname(docx_path), exist_ok=True)
        doc.save(docx_path)
        print(f"  -> Successfully saved summary to {os.path.basename(docx_path)}")

    except Exception as e:
        print(f"❌ Failed to create .docx file: {e}")

def process_emails_live():
    """
    Main function to fetch, process, summarize, and save emails one by one.
    """
    try:
        mail = imaplib.IMAP4_SSL(IMAP_SERVER)
        mail.login(EMAIL, PASSWORD)
        mail.select("inbox")
        print("✅ Logged in.")

        status, messages = mail.search(None, f'(FROM "{SENDER_OF_INTEREST}")')
        if status != "OK": return print("❌ No messages found.")
        
        messages = messages[0].split()
        print(f"Found {len(messages)} emails to process.")

        for num in messages:
            print("-" * 50)
            status, data = mail.fetch(num, "(RFC822)")
            if status != "OK": continue

            msg = email.message_from_bytes(data[0][1])
            subject = msg.get("subject", "No Subject")
            date_str = msg.get("date", "No Date")
            print(f"Processing email from {date_str} | Subject: {subject}")

            # Step 1: Extract content into memory
            text_body, html_body, attachments = "", "", []
            for part in msg.walk():
                content_type = part.get_content_type()
                content_disposition = str(part.get("Content-Disposition"))
                
                if "attachment" in content_disposition:
                    if part.get_filename():
                        attachments.append((part.get_filename(), part.get_payload(decode=True)))
                elif content_type == "text/plain":
                    text_body += part.get_payload(decode=True).decode(part.get_content_charset() or 'utf-8', errors='ignore')
                elif content_type == "text/html":
                    html_body += part.get_payload(decode=True).decode(part.get_content_charset() or 'utf-8', errors='ignore')

            # Step 2: Create a detailed prompt in memory
            prompt = "--- EMAIL BODY ---\n" + text_body + "\n\n"
            if html_body:
                try:
                    dfs = pd.read_html(io.StringIO(html_body))
                    prompt += "--- EXTRACTED TABLES ---\n"
                    for i, df in enumerate(dfs):
                        if not df.empty:
                            prompt += f"Table {i+1}:\n{df.to_markdown(index=False)}\n\n"
                except Exception: pass
            
            if attachments:
                prompt += "--- PDF ATTACHMENTS CONTENT ---\n"
                for name, payload in attachments:
                    if name.lower().endswith('.pdf'):
                        try:
                            with fitz.open(stream=payload, filetype="pdf") as doc:
                                pdf_text = "".join(page.get_text() for page in doc)
                                prompt += f"Content from {name}:\n{pdf_text}\n\n"
                        except Exception: pass

            # Step 3: Call LLM to get summary and company name
            llm_result = get_summary_from_llm(prompt)
            if not llm_result:
                print("  -> Skipping email due to LLM error.")
                continue

            # Step 4: Use LLM output to create folder/file names and save the summary
            company_name = llm_result.get("primary_company_name")
            folder_name = sanitize_filename(company_name) if company_name else "Uncategorized"
            
            file_name = f"{sanitize_filename(date_str)}_{sanitize_filename(subject)}.docx"
            final_docx_path = os.path.join(SUMMARIES_DIR, folder_name, file_name)
            
            save_summary_to_docx(llm_result, final_docx_path)
            
        mail.logout()
        print("\n✅ All emails processed.")

    except Exception as e:
        print(f"An unhandled error occurred: {e}")

if __name__ == "__main__":
    process_emails_live()