import zipfile
import xml.etree.ElementTree as ET

with zipfile.ZipFile("../tests/not_formatted.docx", 'r') as zip_ref:
    xml_file = zip_ref.open('word/styles.xml')
    tree = ET.parse(xml_file)
    root = tree.getroot()
    
    # Обход корневых тегов XML
    for child in root:
        print(child.tag)