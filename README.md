# 🐍 Word to PDF Converter (MS Word, Python, Windows)

A simple and reliable python script to convert Word documents (.docx, .doc) to PDF.
The script was built as a give back to the community after obtaining a [PowerShell script from the Internet](https://superuser.com/questions/17612/batch-convert-word-documents-to-pdfs) that helped me convert 50+ regulatory documents (GDP procedures and forms), enabling me meet a tight deadline. PowerShell script provided in files.

## 🚩 Why this Script
+ Use Microsoft Word via COM, ensuring accuracy through the native MS Word to PDF converter
+ Preserves document formating - essential for me due to tables and flow diagrams
+ Handles real user input with validation and automates destination folder creation for my fellow *lazy evaluators*

## ✅ Features
+ Bulk conversion (50+ documents for the time it takes to convert one using the GUI)
+ Leverages native Word rendering for accurate conversions
+ Accepts Windows copy/paste paths(with single or double quotes) and automatic destination folder creation.
+ Simple CLI 

## ⚙ Requirements
+ Windows - I think even Windows 11 will work
+ MS Word/Office
+ Python 3.x  
Install dependency:  
`pip install pywin32`

## 🧠 How it Works
1. Python launches Word in the background (`word.Visible=False`)
2. Word opens each `.doc/.docx` in the source folder
3. Word uses native SaveAs PDF to convert file (`word.SaveAs(doc, format=17)`)
4. PDF saved in output folder
5. Closes document and loops to next

## 🧩 Improvements?
+ .exe for all (probably once I get through TKinter 🙏🙏)
+ Progress bar and logging (tqdm where art thou?)

## 🤝 Happy converting!
PRs welcome!
