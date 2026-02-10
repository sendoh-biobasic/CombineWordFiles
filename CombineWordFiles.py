import os
import win32com.client

def combine_word_docs_with_images(folder_path, output_filename):
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False  # Don't show Word window

    output_path = os.path.join(folder_path, output_filename)
    doc = word.Documents.Add()

    # Get all .docx files, sorted alphabetically
    files = sorted(f for f in os.listdir(folder_path) if f.lower().endswith('.docx') and f != output_filename)

    if not files:
        print("No .docx files found.")
        return

    for i, filename in enumerate(files):
        file_path = os.path.join(folder_path, filename)
        print(f"Inserting: {file_path}")
        try:
            # Insert file content at end
            doc.Application.Selection.InsertFile(file_path)
            # Add page break if not last
            if i < len(files) - 1:
                doc.Application.Selection.InsertBreak(7)  # 7 = wdPageBreak
        except Exception as e:
            print(f"Error inserting {filename}: {e}")

    # Save and close
    doc.SaveAs(output_path)
    doc.Close(False)
    word.Quit()
    print(f"\n✅ Combined document saved as: {output_path}")

# 📂 Change this to your folder path
folder = r"C:\Users\User\Desktop\Try\converted_docx"
output_doc = "Combined_Document.docx"

combine_word_docs_with_images(folder, output_doc)

