import os 
from pathlib import Path
import win32com.client 
import pythoncom

def word_to_pdf(src, dest):
    # Initialize COM
    pythoncom.CoInitialize()

    # Create Word document instance
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0

    # Acess source files
    files = [f for f in os.listdir(src) if 
             f.lower().endswith(("docx", "doc"))]
    print(f"Found {len(files)} word documents")

    try:
        for file in files:
            print(f"Processing {file}")
            doc_path = os.path.join(src, file)
            pdf_name = os.path.splitext(file)[0] + ".pdf"
            pdf_path = os.path.join(dest, pdf_name)

            # Open Word document
            doc = word.Documents.Open(doc_path) 
            # Save Word document as pdf
            doc.SaveAs(pdf_path, FileFormat=17) 
            doc.Close(False) # Close docx without changes

            print(f"{file} converted to {pdf_name}")

    except Exception as e:
        print(f"❌ An error occured converting {file}: {e}")

    word.Quit()
    pythoncom.CoUninitialize()

 # ========================================================
 # CLI
 # ========================================================   
if __name__ == "__main__":
    while True:
        src = input("📁 Enter source folder [or 'exit]: ").strip().strip('"').strip("'")
        if src.lower() == 'exit':
            print("👋 See you again")
            break
        if not os.path.isdir(src):
            print("📛Invalid source folder")
            continue

        dest = input("📁 Enter destination folder or press Enter for destination = Desktop/converted_docs: ").strip().strip("'").strip('"')

        if dest.lower() == 'exit':
            print("👋 See you again")
            break

        if not dest:
            dest = str(Path.home()/"Desktop"/"converted_docs")
            os.makedirs(dest, exist_ok=True)
            
        word_to_pdf(src, dest)
        print(f"🙌 Converted {len(os.listdir(dest))} documents") 
       
