# PDF to Excel Converter

A powerful and user-friendly Streamlit application that converts PDF files to Excel spreadsheets with customizable extraction options. Perfect for data analysis, reporting, and data migration tasks.

## Features ✨

- **Multiple PDF Support**: Convert single or multiple PDF files in one go
- **Customizable Extraction**: Choose specific pages or extract from the entire document
- **Table Detection**: Smart detection of tabular data in PDFs
- **Clean Output**: Formatted Excel files for easy data manipulation
- **User-Friendly Interface**: Intuitive web-based interface with real-time progress
- **Batch Processing**: Process multiple files simultaneously
- **Preserves Formatting**: Maintains table structures and text formatting

## Prerequisites 🛠️

- Python 3.8 or higher
- pip (Python package manager)

## Installation 📥

1. Clone the repository:
   ```bash
   git clone [your-repository-url]
   cd pdf_to_excel_streamlit
   ```

2. Create and activate a virtual environment (recommended):
   ```bash
   python -m venv venv
   .\venv\Scripts\activate  # On Windows
   ```

3. Install the required packages:
   ```bash
   pip install -r requirements.txt
   ```
   
   If you don't have a requirements.txt yet, install the dependencies manually:
   ```bash
   pip install streamlit PyPDF2 pandas openpyxl pdfplumber
   ```

## Usage 🚀

1. Run the application:
   ```bash
   streamlit run app.py
   ```

2. Open your web browser and navigate to `http://localhost:8501`

3. Upload your PDF file(s) using the file uploader

4. Configure extraction options:
   - Select specific pages or extract all
   - Choose output format (XLSX)
   - Set advanced options if needed

5. Click "Convert" and wait for the process to complete

6. Download the converted Excel file(s) directly from the interface

## Project Structure 📁

```
pdf_to_excel_streamlit/
├── app.py              # Main Streamlit application
├── app_new_one.py      # Alternative/updated version of the app
├── converted_files/    # Directory for storing converted files
├── requirements.txt    # Python dependencies
└── README.md           # This file
```

## Contributing 🤝

Contributions are welcome! Please feel free to submit a Pull Request.

## License 📄

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## Support 💬

For support, please open an issue in the repository or contact the maintainers.

---

Made with ❤️ by [Your Name]
