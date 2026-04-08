import os
import ollama
import tkinter as tk
from tkinter import filedialog
from docx import Document
from docx.shared import Pt

def select_folders():
    root = tk.Tk()
    root.withdraw()  # Hide the main tkinter window
    root.attributes("-topmost", True) # Bring the dialog to the front

    print("--- Step 1: Select Folder containing Source Documents ---")
    source = filedialog.askdirectory(title="Select Source Folder (Input)")
    
    print("--- Step 2: Select Folder for Translated Documents ---")
    destination = filedialog.askdirectory(title="Select Destination Folder (Output)")
    
    root.destroy()
    return source, destination

def translate_text(text, target_lang, model_name):
    if not text.strip() or len(text) < 2:
        return text
    
    prompt = f"Translate the following text to {target_lang}. Preserve the meaning and tone. Output ONLY the translation:\n\n{text}"
    try:
        response = ollama.generate(model=model_name, prompt=prompt)
        return response['response'].strip()
    except Exception as e:
        print(f"Error communicating with Ollama: {e}")
        return text

def process_doc(file_path, output_path, target_lang, model_name):
    try:
        doc = Document(file_path)
        
        # Collect all paragraphs from the main body and all table cells
        all_paras = list(doc.paragraphs)
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    all_paras.extend(cell.paragraphs)

        for para in all_paras:
            for run in para.runs:
                original_text = run.text.strip()
                if original_text:
                    translated = translate_text(original_text, target_lang, model_name)
                    
                    # Basic layout protection: shrink font if translation is much longer
                    if len(translated) > len(original_text) * 1.3 and run.font.size:
                        try:
                            run.font.size = Pt(run.font.size.pt - 1)
                        except:
                            pass
                    
                    run.text = translated
        
        doc.save(output_path)
        return True
    except Exception as e:
        print(f"Could not process {file_path}: {e}")
        return False

def main():
    # 1. Get Folders
    source_dir, output_dir = select_folders()
    if not source_dir or not output_dir:
        print("Folder selection cancelled. Exiting.")
        return

    # 2. Get Language and Model
    print("\n--- Step 3: Configuration ---")
    target_lang = input("Enter the target language (e.g., German, Spanish, French): ").strip()
    if not target_lang:
        target_lang = "German" # Default
    
    model_name = "translategemma:4b"

    # 3. Process Files
    files = [f for f in os.listdir(source_dir) if f.endswith(".docx") and not f.startswith("~$")]
    
    if not files:
        print("No .docx files found in the source folder.")
        return

    print(f"\nFound {len(files)} files. Starting translation...\n")

    for filename in files:
        print(f"Translating: {filename}...")
        input_path = os.path.join(source_dir, filename)
        output_path = os.path.join(output_dir, f"TR_{target_lang}_{filename}")
        
        success = process_doc(input_path, output_path, target_lang, model_name)
        if success:
            print(f"Successfully saved to {output_dir}")

    print("\nAll tasks completed!")

if __name__ == "__main__":
    main()