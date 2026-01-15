import os 

def create_edge_batch_file(pdf_path, page_number, output_folder):

    # Normalize path for file:/// protocol
    pdf_path_normalized = pdf_path.replace("\\", "/")
    
    batch_content = f'''@echo off
start msedge "file:///{pdf_path_normalized}#page={page_number}"
'''
    
    # Create safe filename
    pdf_name = pdf_path.split("\\")[-1].replace(".pdf", "")
    batch_filename = f"open_{pdf_name}_page{page_number}.bat"
    batch_filepath = f"{output_folder}\\{batch_filename}"
    os.makedirs(output_folder, exist_ok=True)

    with open(batch_filepath, 'w') as f:
        f.write(batch_content)
    
    return batch_filepath


def create_url_shortcut(pdf_path, page_number, output_folder):
    # Normalize path for file:/// protocol
    pdf_path_normalized = pdf_path.replace("\\", "/")
    
    # Create .url file content
    url_content = f"""[InternetShortcut]
URL=file:///{pdf_path_normalized}#page={page_number}
"""
    
    # Create safe filename
    pdf_name = pdf_path.split("\\")[-1].replace(".pdf", "")
    url_filename = f"{pdf_name}_page{page_number}.url"
    url_filepath = f"{output_folder}\\{url_filename}"

    os.makedirs(output_folder, exist_ok=True)

    # Write the file
    with open(url_filepath, 'w') as f:
        f.write(url_content)
    
    return url_filepath
