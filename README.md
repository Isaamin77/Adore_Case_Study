This project processes semi structured financial documents (PDF, DOCX, TXT) and automatically extracts key information such as ISIN, issuer, instrument code, maturity date, coupon and notional amounts if they are present.  
The extracted data is saved in JSON files and a `summary.csv` for quick comparison.  
The pipeline uses regular expressions for strict financial patterns and spaCy NLP for entity recognition.


To run this project you will need Python 3.9 or higher, Visual Studio Code (or any IDE) and the following Python libraries: spacy, pdfplumber, python-docx along with the spaCy English model en_core_web_sm

