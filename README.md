# SoF Event Extractor

A web application for extracting Statement of Facts (SoF) events from PDF, Word documents, or pasted text. Designed for laytime intelligence and event analysis in shipping and logistics.

---

## Technologies Used

- **Python**: Core backend logic and data processing.
- **Flask**: Lightweight web framework for the user interface and API endpoints.
- **Azure OCR API**: Used for extracting text from scanned PDF documents (images).
- **python-docx**: For reading DOC/DOCX files.
- **PyPDF2**: For extracting text from PDF files.
- **requests**: For making API calls (e.g., Azure OCR).
- **pandas**: For structuring and exporting extracted data.
- **re (Regex)**: For pattern-based extraction (initial approach).
- **spaCy / nltk**: For NLP-based named entity and relation extraction (final approach).

---

## Project Approach

Initially, we considered training a machine learning model using varied datasets for event extraction.
However, due to the lack of sufficient labeled data, we shifted to using Python regular expressions for pattern-based extraction. While regex provided some results, it was not robust or efficient for the diverse formats of SoF documents.
To improve accuracy, we adopted a Named Event Extraction approach using NLP techniques, focusing on extracting entities (events) and their relationships, which significantly enhanced the extraction quality.

---

## Architecture

```mermaid
flowchart TD
    A[User Uploads SoF File or Pastes Text] --> B{Is PDF Scanned?}
    B -- Yes --> C[Azure OCR API: Extract Text]
    B -- No --> D[Extract Text Directly]
    C --> E[Text Extraction Pipeline]
    D --> E
    E --> F[NLP Named Event & Relation Extraction]
    F --> G[Structured Event Data]
    G --> H[Download as JSON/CSV or View in UI]
```

### Components

- **Frontend (Flask Templates):** Simple web interface for file upload, text input, and result display.
- **Backend (Flask App):** Handles file uploads, invokes OCR if needed, and manages the extraction pipeline.
- **OCR Layer (Azure OCR API):** Converts scanned PDFs to text.
- **Extraction Pipeline:**
  - **Regex Extraction:** Early-stage pattern matching (now mostly replaced).
  - **NLP Extraction:** Named entity and relation extraction for robust event identification.
- **Output:** Structured events (event, start, end, notes, source) available for download or further processing.

---

## Installation

### Prerequisites

- Python 3.10 or higher
- pip (Python package manager)
- Azure OCR credentials for scanned PDF support(We have removed the keys for security purpose).

### Required Libraries

Install all dependencies using:

```sh
pip install -r requirements.txt
```

If you don’t have a `requirements.txt`, install manually:

```sh
pip install flask python-docx PyPDF2 requests pandas spacy nltk
```

For NLP, you may need to download language models:

```sh
python -m spacy download en_core_web_sm
```

---

## Running the Project

1. **Clone the repository:**
    ```sh
    git clone https://github.com/ankitkumar-09/SoFs-Event-Extractor
    cd SoFs-Event-Extractor
    ```

2. **Install dependencies:**
    ```sh
    pip install -r requirements.txt
    ```

3. **(Optional) Set up Azure OCR credentials**  
   Add your Azure OCR API key and endpoint in your environment variables or directly in the code (see `extractor.py`).

4. **Run the Flask app:**
    ```sh
    python app.py
    ```

5. **Access the app:**  
   Open your browser and go to [http://localhost:5000](http://localhost:5000)

   - The backend runs on **port 5000** by default.

---

## Usage

- **Upload File:** Drag & drop or browse to upload a PDF/DOC/DOCX SoF file.
- **Force OCR:** Enable if your PDF is scanned (not text-based).
- **Paste Text:** Paste SoF text directly for extraction.
- **Download:** Export extracted events as JSON or CSV.

---

## Project Structure

- `app.py`: Main Flask application.
- `extractor.py`: Logic for extracting events and OCR.
- `templates/`: HTML templates for the web interface.
- `requirements.txt`: Python dependencies.

---
