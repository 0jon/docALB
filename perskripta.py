import json
import os
import sys
import traceback
import time
from pathlib import Path

try:
    from docx import Document
    from docx.shared import RGBColor
except ImportError:
    print("Error: 'python-docx' module not found.")
    sys.exit(1)

try:
    from deep_translator import GoogleTranslator
except ImportError:
    print("Error: 'deep-translator' module not found.")
    sys.exit(1)

# Initialize translator once
translator = GoogleTranslator(source='en', target='sq')

# ANSI color codes
GREEN = "\033[92m"
RESET = "\033[0m"

def print_ascii_art():
    art = r"""
                                                                     
▄▄▄▄▄▄▄    ▄▄▄▄▄▄▄ ▄▄▄▄▄▄▄                                           
███▀▀███▄ ███▀▀▀▀▀ ███▀▀███▄       ▄▄           ▀▀         ██        
███▄▄███▀ ███▄▄    ███▄▄███▀ ▄█▀▀▀ ██ ▄█▀ ████▄ ██  ████▄ ▀██▀▀ ▀▀█▄ 
███▀▀▀▀   ███      ███▀▀██▄  ▀███▄ ████   ██ ▀▀ ██  ██ ██  ██  ▄█▀██ 
███       ▀███████ ███  ▀███ ▄▄▄█▀ ██ ▀█▄ ██    ██▄ ████▀  ██  ▀█▄██ 
                                                    ██               
                                                    ▀▀      
    """
    print(GREEN + art)
    print("==================================================" + RESET)

class TreeProgress:
    def __init__(self):
        self.last_parts = []

    def update(self, file_path_str):
        path = Path(file_path_str)
        parts = list(path.parts)
        try:
            if "English Manuals of Experiments" in parts:
                start_idx = parts.index("English Manuals of Experiments")
                relevant_parts = parts[start_idx:]
            else:
                relevant_parts = parts[-4:]
        except ValueError:
            relevant_parts = parts[-4:]

        current_folders = relevant_parts[:-1]
        file_name = relevant_parts[-1]
        
        common_depth = 0
        for i in range(min(len(self.last_parts), len(current_folders))):
            if self.last_parts[i] == current_folders[i]:
                common_depth += 1
            else:
                break
        
        for i in range(common_depth, len(current_folders)):
            folder = current_folders[i]
            indent = "  " * i
            if i == 0:
                print(f"{folder}")
            else:
                print(f"{indent}└── {folder}")
        
        file_indent = "  " * len(current_folders)
        print(f"{file_indent}└── {file_name}", end=" ... ", flush=True)
        
        self.last_parts = current_folders

    def success(self):
        print("DONE")
        
    def failure(self, msg):
        print(f"FAILED ({msg})")

def get_base_dir():
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).parent
    return Path(__file__).parent.resolve()

def scan_and_generate_inventory(target_dir_name="English Manuals of Experiments", output_filename="translation_inventory.json"):
    base_dir = get_base_dir()
    target_dir = base_dir / target_dir_name
    
    if not target_dir.exists():
        print(f"[!] Error: Target directory '{target_dir}' does not exist.")
        return

    inventory = []
    supported_extensions = {'.doc', '.docx'}

    print(f"[-] Scanning directory: {target_dir}")

    for root, dirs, files in os.walk(target_dir):
        dirs.sort()
        files.sort()
        
        for file in files:
            if file.startswith('~$'):
                continue
            
            file_path = Path(root) / file
            
            if file_path.suffix.lower() in supported_extensions:
                original_abs_path = str(file_path.resolve())
                rel_path = file_path.relative_to(target_dir)
                
                albanian_root_name = target_dir_name.replace("English", "Albanian")
                albanian_dir = base_dir / albanian_root_name
                
                output_filename_al = f"AL-{file}"
                output_path_al = albanian_dir / rel_path.parent / output_filename_al
                
                entry = {
                    "original_file_name": file,
                    "original_path": original_abs_path,
                    "output_path_albanian": str(output_path_al),
                    "status": "pending"
                }
                inventory.append(entry)

    inventory.sort(key=lambda x: x['original_path'])

    for i, entry in enumerate(inventory, 1):
        entry['id'] = i
        inventory[i-1] = {k: entry[k] for k in ['id', 'original_file_name', 'original_path', 'output_path_albanian', 'status']}

    output_file_path = base_dir / output_filename
    
    try:
        with open(output_file_path, 'w', encoding='utf-8') as f:
            json.dump(inventory, f, indent=4, ensure_ascii=False)
        print(f"[*] Successfully generated inventory with {len(inventory)} files.")
        print(f"[*] Output saved to: {output_file_path}")
    except Exception as e:
        print(f"[!] Error writing JSON file: {e}")

def translate_text(text):
    if not text:
        return text
        
    # Preserve whitespace
    leading_space = text[:len(text) - len(text.lstrip())]
    trailing_space = text[len(text.rstrip()):]
    stripped_text = text.strip()
    
    if not stripped_text:
        return text
        
    try:
        result = translator.translate(stripped_text)
        return leading_space + result + trailing_space if result else text
    except Exception:
        return text

def process_document(file_entry, tree_tracker=None):
    original_path = Path(file_entry['original_path'])
    output_path = Path(file_entry['output_path_albanian'])
    
    if tree_tracker:
        tree_tracker.update(str(original_path))
    else:
        print(f"Processing {original_path.name}...", end=" ")

    if not original_path.exists():
        if tree_tracker: tree_tracker.failure("Source not found")
        else: print("Source not found")
        return False

    try:
        doc = Document(original_path)
        
        def process_container(container):
            # Process paragraphs
            for paragraph in container.paragraphs:
                for run in paragraph.runs:
                    # Translate if content exists
                    if run.text.strip():
                        run.text = translate_text(run.text)
                    
                    # Force text color to black for ALL runs to ensure visibility
                    # This fixes issues where original text was white or invisible
                    try:
                        run.font.color.rgb = RGBColor(0, 0, 0)
                        run.font.color.theme_color = None
                    except Exception:
                        pass # Ignore if font color can't be set
            
            # Process tables
            for table in container.tables:
                for row in table.rows:
                    for cell in row.cells:
                        process_container(cell)

        # Process body
        process_container(doc)

        # Process headers and footers
        for section in doc.sections:
            # Headers
            for header in [section.header, section.first_page_header, section.even_page_header]:
                if header:
                    process_container(header)
            # Footers
            for footer in [section.footer, section.first_page_footer, section.even_page_footer]:
                if footer:
                    process_container(footer)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(output_path)
        
        if tree_tracker: tree_tracker.success()
        else: print("DONE")
        return True

    except Exception as e:
        if tree_tracker: tree_tracker.failure(str(e))
        else: print(f"Error: {e}")
        return False

def main():
    print_ascii_art()
    
    base_dir = get_base_dir()
    inventory_file = base_dir / "translation_inventory.json"
    inventory = []
    
    if inventory_file.exists():
        try:
            with open(inventory_file, 'r', encoding='utf-8') as f:
                inventory = json.load(f)
            print(f"Loaded {len(inventory)} files from inventory.\n")
        except json.JSONDecodeError:
            print("Error: Failed to decode inventory JSON.")
    else:
        print("Inventory file not found. Please generate it first.\n")

    while True:
        print("\nChoose mode:")
        print("1. Single File")
        print("2. Range of IDs")
        print("3. Generate/Update Inventory(JSON)")
        print("q. Quit")
        
        mode = input("\nSelect option: ").strip().lower()
        
        if mode == 'q':
            break
            
        if mode == '3':
            scan_and_generate_inventory()
            # Reload inventory
            if inventory_file.exists():
                with open(inventory_file, 'r', encoding='utf-8') as f:
                    inventory = json.load(f)
            continue

        if not inventory:
            print("Inventory is empty. Please generate it first (Option 3).")
            continue

        files_to_process = []
        
        if mode == '1':
            try:
                target_id = int(input("Enter File ID: "))
                entry = next((item for item in inventory if item["id"] == target_id), None)
                if entry:
                    files_to_process = [entry]
                else:
                    print(f"ID {target_id} not found.")
            except ValueError:
                print("Invalid ID.")
                
        elif mode == '2':
            try:
                start_id = int(input("Start ID: "))
                end_id = int(input("End ID: "))
                files_to_process = [item for item in inventory if start_id <= item.get('id', 0) <= end_id]
                if not files_to_process:
                    print("No files found in that range.")
            except ValueError:
                print("Invalid IDs.")
        else:
            print("Invalid option.")
            continue
            
        if files_to_process:
            print(f"\nStarting translation for {len(files_to_process)} files...\n")
            tracker = TreeProgress()
            for entry in files_to_process:
                process_document(entry, tracker)
            print("\nBatch completed.")

if __name__ == "__main__":
    main()
