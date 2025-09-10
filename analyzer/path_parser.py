import os
import xml.etree.ElementTree as ET
from collections import defaultdict

def parse_paths_from_folder(folder_path):
    path_to_files = defaultdict(set)
    xml_files = [f for f in os.listdir(folder_path) if f.endswith(".xml")]

    for xml_file in xml_files:
        full_path = os.path.join(folder_path, xml_file)
        try:
            tree = ET.parse(full_path)
            root = tree.getroot()
            for processo in root.findall(".//processo"):
                path = processo.attrib.get("path")
                if path:
                    path_to_files[path].add(xml_file)
        except ET.ParseError as e:
            print(f"[!] Errore parsing '{xml_file}': {e}")
        except Exception as e:
            print(f"[!] Errore in '{xml_file}': {e}")

    return path_to_files