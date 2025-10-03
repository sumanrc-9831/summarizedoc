import logging
import os
import pyodbc
from transformers import BartTokenizer, BartForConditionalGeneration
from docx import Document
import fitz  # PyMuPDF
from pptx import Presentation
import tempfile
import win32com.client as win32
import math

# Set up logging
logging.basicConfig(filename=r"C:\Path\application.log",
                    format="%(asctime)s - %(levelname)s - %(message)s",
                    level=logging.INFO)

logger = logging.getLogger()

os.environ['CURL_CA_BUNDLE'] = ''

class Summarizer:
    def __init__(self, directory):
        self.directory = directory
        self.tokenizer = BartTokenizer.from_pretrained('facebook/bart-large-cnn')
        self.model = BartForConditionalGeneration.from_pretrained('facebook/bart-large-cnn')

        self.conn_str = 'DRIVER={ODBC Driver 17 for SQL Server};SERVER=serverpath;DATABASE=db_summ_test;UID=sumsa;PWD=pass@123'
        self.conn = pyodbc.connect(self.conn_str)
        self.cursor = self.conn.cursor()

    def summarize_text(self, text, max_length=300, min_length=50, length_penalty=2.0):
        try:
            inputs = self.tokenizer.encode(text, return_tensors="pt", max_length=1024, truncation=True)
            summary_ids = self.model.generate(
                inputs,
                max_length=max_length,
                min_length=min_length,
                length_penalty=length_penalty,
                num_beams=4,
                early_stopping=True
            )
            summary = self.tokenizer.decode(summary_ids[0], skip_special_tokens=True)
            return summary
        except Exception as e:
            logger.error(f"Error summarizing text: {e}")
            return ""

    def get_files(self, filetypes):
        all_files = []
        all_filepaths = []
        for root, _, files in os.walk(self.directory):
            for file in files:
                if file.endswith(filetypes):
                    file_path = os.path.join(root, file)
                    all_filepaths.append(file_path)
                    all_files.append(file)
        logger.info(f"Found {len(all_filepaths)} files.")
        return all_files, all_filepaths

    def read_docx(self, file_path):
        try:
            doc = Document(file_path)
            return "\n".join(paragraph.text for paragraph in doc.paragraphs)
        except Exception as e:
            logger.error(f"Error reading .docx file {file_path}: {e}")
            return ""

    def read_pdf(self, file_path):
        try:
            text = ""
            pdf_document = fitz.open(file_path)
            for page_num in range(len(pdf_document)):
                text += pdf_document.load_page(page_num).get_text()
            return text
        except Exception as e:
            logger.error(f"Error reading PDF file {file_path}: {e}")
            return ""

    def read_pptx(self, file_path):
        try:
            prs = Presentation(file_path)
            text = ""
            for slide in prs.slides:
                for shape in slide.shapes:
                    if hasattr(shape, "text"):
                        text += shape.text + "\n"
            return text
        except Exception as e:
            logger.error(f"Error reading .pptx file {file_path}: {e}")
            return ""

    def convert_doc_to_docx_temp(self, doc_file_path):
        try:
            with tempfile.NamedTemporaryFile(delete=False, suffix='.docx') as temp_file:
                temp_file_path = temp_file.name
            
            word = win32.gencache.EnsureDispatch('Word.Application')
            doc = word.Documents.Open(doc_file_path)
            doc.SaveAs(temp_file_path, FileFormat=16)
            doc.Close()
            word.Quit()
            return temp_file_path
        except Exception as e:
            logger.error(f"Error converting .doc file {doc_file_path} to .docx: {e}")
            return None

    def read_docm(self, file_path):
        return self.read_docx(file_path)

    def summarize_file(self, file_path):
        filename = os.path.basename(file_path)
        logger.info(f"Processing file: {filename}")

        if not os.path.isfile(file_path):
            logger.error(f"File not found: {file_path}")
            return
        
        file_extension = os.path.splitext(file_path)[1].lower()

        try:
            if file_extension == '.doc':
                docx_file_path = self.convert_doc_to_docx_temp(file_path)
                if docx_file_path:
                    text = self.read_docx(docx_file_path)
                    os.remove(docx_file_path)  # Remove the temporary file
            elif file_extension in ['.docx', '.docm']:
                text = self.read_docx(file_path)
            elif file_extension == '.pdf':
                text = self.read_pdf(file_path)
            elif file_extension == '.pptx':
                text = self.read_pptx(file_path)
            else:
                logger.error(f"Unsupported file type: {file_extension}")
                print(f"Unsupported file type: {file_extension}") 
                return

            if text:
                logger.info(f"Extracted text from {file_path}: {text[:100]}...")
                summary = self.summarize_text(text)
                summary = summary.replace("\u2009", " ").replace("\xa0", " ").replace("\u202a", " ").replace("\u2033", '"')
                logger.info(f"Summary for {filename}:\n{summary}\n")
                self.update_summary_in_db(filename, summary)
            else:
                logger.warning(f"No text extracted from {file_path}")
        except Exception as e:
            logger.error(f"An error occurred while summarizing {file_path}: {e}")

    def update_summary_in_db(self, filename, summary):
        sql_update = "UPDATE db.summary_table SET Summaryfield = ?, Summaryfield_Timestamp = GETDATE() WHERE filename = ?"
        try:
            logger.info(f"Updating summary for {filename} in the database.")
            self.cursor.execute(sql_update, (summary, filename))
            self.conn.commit()
            logger.info(f"Successfully updated summary for {filename}.")
        except Exception as e:
            logger.exception(f"Error updating SQL filenames: {e}")

    def update_sql_filenames(self, filepaths):
        if not filepaths:
            logger.warning("No files provided to update.")
            return

        # Batch size (adjust to a safe limit below the SQL parameter limit)
        batch_size = 2000  # Adjust as needed

        # Convert filepaths to filenames
        filenames = [os.path.basename(filepath) for filepath in filepaths]

        total_batches = math.ceil(len(filenames) / batch_size)
        files_to_summarize = set()

        for i in range(total_batches):
            batch_filenames = filenames[i*batch_size:(i+1)*batch_size]
            placeholders = ', '.join('?' for _ in batch_filenames)
            sql_select = f"SELECT Summaryfield FROM summary_table WHERE Summary is null AND filename IN ({placeholders})"

            try:
                logger.info(f"Executing batch {i+1}/{total_batches} query: {sql_select} with params: {batch_filenames}")
                self.cursor.execute(sql_select, batch_filenames)
                sql_filenames = {row[0] for row in self.cursor.fetchall()}
                logger.info(f"Filenames from database (batch {i+1}/{total_batches}): {sql_filenames}")

                files_to_summarize.update({fp for fp in filepaths if os.path.basename(fp) in sql_filenames})

                # Summarize files in the batch
                for filepath in files_to_summarize:
                    self.summarize_file(filepath)

                # Commit changes after processing each batch
                self.conn.commit()
                logger.info(f"Committed changes after processing batch {i+1}/{total_batches}.")
            except Exception as e:
                logger.error(f"Error updating SQL filenames (batch {i+1}/{total_batches}): {e}")

        self.cursor.close()
        self.conn.close()            
                        
if __name__ == "__main__":
    directory = r'F:\source_file_path'
    filetypes = ('.pdf', '.docx', '.docm', '.pptx')
    
    summarizer = Summarizer(directory)    
    all_files, _ = summarizer.get_files(filetypes)
    summarizer.update_sql_filenames(_)