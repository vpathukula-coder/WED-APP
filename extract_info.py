import zipfile
import re
import os

def extract_placeholders(docx_path):
    placeholders = set()
    with zipfile.ZipFile(docx_path, 'r') as z:
        for file in z.namelist():
            if file.startswith('word/') and file.endswith('.xml'):
                content = z.read(file).decode('utf-8', errors='ignore')
                # Look for patterns like {{FIELD}}, [FIELD], <FIELD>, or even just words in ALL CAPS if they look like variables
                # But typically they are {{...}} or similar.
                # Let's also look for common markers like "Name:", "Date:", etc.
                
                # Try finding {{...}}
                curly = re.findall(r'\{\{(.*?)\}\}', content)
                placeholders.update(curly)
                
                # Try finding [...]
                bracket = re.findall(r'\[(.*?)\]', content)
                placeholders.update(bracket)
                
                # Try finding <...>
                angle = re.findall(r'<(.*?)>', content) # This might match XML tags, need to be careful
                # Just for inspection, let's print some text
                text = re.sub('<.*?>', '', content)
                with open('extracted_text.txt', 'a', encoding='utf-8') as f:
                    f.write(f"\n--- {file} ---\n")
                    f.write(text)

if __name__ == "__main__":
    if os.path.exists('extracted_text.txt'):
        os.remove('extracted_text.txt')
    extract_placeholders('NOTE FILE (2).docx')
