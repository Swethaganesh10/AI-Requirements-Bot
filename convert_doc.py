import win32com.client
from pathlib import Path
import sys
import time

def convert_doc_to_docx(doc_path: Path):
    """Convert .doc to .docx using Word COM automation"""
    
    if doc_path.suffix.lower() != '.doc':
        print(f"File {doc_path} is not a .doc file")
        return None
    
    # Output path
    docx_path = doc_path.parent / f"{doc_path.stem}.docx"
    
    print(f"Converting: {doc_path.name}")
    print(f"Output: {docx_path.name}")
    
    word = None
    doc = None
    
    try:
        # Start Word
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        
        # Open the .doc file
        print("Opening document...")
        doc = word.Documents.Open(str(doc_path.resolve()), ReadOnly=False)
        
        # Save as .docx (FileFormat=16 is for .docx)
        print("Converting to .docx...")
        doc.SaveAs2(str(docx_path.resolve()), FileFormat=16)
        
        print(f"✅ Successfully converted to: {docx_path.name}")
        return docx_path
        
    except Exception as e:
        print(f"❌ Error during conversion: {e}")
        return None
        
    finally:
        # Clean up
        if doc:
            try:
                doc.Close(False)
            except:
                pass
        if word:
            try:
                word.Quit()
            except:
                pass
        time.sleep(1)  # Give Word time to close


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python convert_doc.py <path_to_doc>")
        sys.exit(1)
    
    doc_path = Path(sys.argv[1])
    
    if not doc_path.exists():
        print(f"Error: File not found: {doc_path}")
        sys.exit(1)
    
    docx_path = convert_doc_to_docx(doc_path)
    
    if docx_path and docx_path.exists():
        print(f"\nYou can now run inspection on: {docx_path.name}")
    else:
        print("\nConversion failed")