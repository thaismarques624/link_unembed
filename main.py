import glob
import re
import datetime
import os
import sys
from docx import Document
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement

##===============================================
# 1) Upload arquivo (via pasta Import)
##===============================================
def now():
    return datetime.datetime.now()
start_total = now()

def format_duration(td: datetime.timedelta) -> str:
    """Formata timedelta em hh:mm:ss.ms"""
    total_seconds = int(td.total_seconds())
    ms = int(td.microseconds / 1000)

    h = total_seconds // 3600
    m = (total_seconds % 3600) // 60
    s = total_seconds % 60

    return f"{h:02d}:{m:02d}:{s:02d}.{ms:03d}"

print(f"🟢 Início do processamento: {start_total.strftime('%d/%m/%Y %H:%M:%S')}")

IMPORT_DIR = "./files/Import"
EXPORT_DIR = "./files/Export"

# Cria as pastas se não existirem
os.makedirs(IMPORT_DIR, exist_ok=True)
os.makedirs(EXPORT_DIR, exist_ok=True)

print("📂 Coloque os arquivos .docx na pasta, se não tiver feito:")
print(os.path.abspath(IMPORT_DIR))
print("Depois execute novamente o script.\n")

# Verifica se há arquivos
docx_files = glob.glob(os.path.join(IMPORT_DIR, "*.docx"))

if not docx_files:
    print("❌ Nenhum arquivo .docx encontrado em files/Import")
    sys.exit(1)


##===============================================
# 2) Funções para detectar hyperlinks "embutidos"
#  e inserir o link por extenso entre <>
##===============================================

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

def clean_text(text: str) -> str:
    """Limpa o nome do link, remove quebra de linhas e tabs, remove 
    espaços duplicados e trim"""

    if not text:
        return ""
    text = text.replace("\n", " ").replace("\t", " ")
    text = re.sub(r"\s+", " ", text)
    return text.strip()

def iter_paragraphs(doc):
    for p in doc.paragraphs:
        yield p
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p
                for t2 in cell.tables:
                    for r2 in t2.rows:
                        for c2 in r2.cells:
                            for p2 in c2.paragraphs:
                                yield p2

def paragraph_hyperlink_elements(paragraph):
    return paragraph._p.findall(qn("w:hyperlink"))

def get_hyperlink_url(doc_part, hyperlink_elm):
    r_id = hyperlink_elm.get(qn("r:id"))
    if not r_id:
        return None
    rel = doc_part.rels.get(r_id)
    if not rel or rel.reltype != RT.HYPERLINK:
        return None
    return rel.target_ref

def hyperlink_display_text(hyperlink_elm):
    texts = []
    for t in hyperlink_elm.findall(".//w:t", namespaces={"w":W_NS}):
        if t.text:
            texts.append(t.text)
    return "".join(texts)

def append_url_and_name_after_hyperlink(paragraph, hyperlink_elm, url):
    if not url:
        return False
    
    raw_name = hyperlink_display_text(hyperlink_elm)
    clean_name = clean_text(raw_name) or "link"

    sufix = f" <{url}|{clean_name}>"

    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = sufix
    r.append(t)

    parent = hyperlink_elm.getparent()
    idx = parent.index(hyperlink_elm)
    parent.insert(idx + 1, r)

    return True

##===============================================
# 3) Processar o documento e salvar novo .docx
##===============================================

path_files_docx = glob.glob(r"./files/Import/*.docx")
print(f"{len(path_files_docx)} files found. Available .docx files in the current directory: ", path_files_docx)

for input_path in path_files_docx:
    #print("Processing file:", input_path)
    doc = Document(input_path)

    changed = 0
    for p in iter_paragraphs(doc):
        for h in paragraph_hyperlink_elements(p):
            url = get_hyperlink_url(doc.part, h)
            if append_url_and_name_after_hyperlink(p, h, url):
                changed += 1
    
    output_path = input_path.replace("Import", "Export")
    doc.save(output_path)

    print(f"\nConcluído! Links ajustados: {changed}")

# ===============================================
# 4) Tempo total de processamento
# ===============================================

end_total = now()

print("\n🔴 Fim do processamento:", end_total.strftime('%d/%m/%Y %H:%M:%S'))
print("⏱ Tempo total de processamento:", format_duration(end_total - start_total)) 

