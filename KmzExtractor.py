import zipfile
import xml.etree.ElementTree as ET
import os
import re
import shutil
import tkinter as tk
from tkinter import filedialog, messagebox
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn

def clean_text_standard(text):
    """Remove espaços, pontos e padroniza o nome para ordenação e exibição"""
    if not text: return ""
    # Remove espaços, remove pontos extras e garante o padrão LU-01
    return text.strip().replace(' ', '').replace('.', '-')

def natural_key(string_):
    """Função auxiliar para ordenação natural (ex: LU-2 antes de LU-10)"""
    cleaned = clean_text_standard(string_)
    return [int(s) if s.isdigit() else s.lower() for s in re.split(r'(\d+)', cleaned)]

def configurar_fonte_arial(doc):
    """Configura a fonte padrão do documento para Arial 11"""
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Arial'
    font.size = Pt(11)
    r = style.element.rPr.rFonts
    r.set(qn('w:ascii'), 'Arial')
    r.set(qn('w:hAnsi'), 'Arial')
    r.set(qn('w:eastAsia'), 'Arial')

def process_kmz_logic(kmz_file_path, output_dir, gerar_fotos, gerar_tabela):
    temp_raw = os.path.join(output_dir, "temp_raw")
    if not os.path.exists(temp_raw): os.makedirs(temp_raw)

    with zipfile.ZipFile(kmz_file_path, 'r') as kmz_ref:
        kmz_ref.extractall(temp_raw)
        kml_name = next((n for n in kmz_ref.namelist() if n.lower().endswith('.kml')), None)

    kml_path = os.path.join(temp_raw, kml_name)
    ET.register_namespace("", "http://www.opengis.net/kml/2.2")
    namespace = {'kml': 'http://www.opengis.net/kml/2.2'}
    tree = ET.parse(kml_path)
    root = tree.getroot()

    # --- INICIALIZAR DOCUMENTOS ---
    doc_fotos = Document() if gerar_fotos else None
    if doc_fotos: configurar_fonte_arial(doc_fotos)
    
    doc_resumo = Document() if gerar_tabela else None
    if doc_resumo:
        configurar_fonte_arial(doc_resumo)
        sec_res = doc_resumo.sections[-1]
        sec_res.orientation = WD_ORIENT.LANDSCAPE
        sec_res.page_width, sec_res.page_height = sec_res.page_height, sec_res.page_width
        sec_res.top_margin = sec_res.bottom_margin = sec_res.left_margin = sec_res.right_margin = Inches(0.5)

    # --- COLETA E ORDENAÇÃO DOS PLACEMARKS ---
    placemarks = root.findall('.//kml:Placemark', namespace)
    
    # Ordenação Crítica: Limpa os nomes antes de comparar para evitar saltos na lista
    placemarks.sort(key=lambda x: natural_key(x.find('kml:name', namespace).text if x.find('kml:name', namespace) is not None else ""))

    current_table = None

    for index, placemark in enumerate(placemarks):
        name_node = placemark.find('kml:name', namespace)
        raw_name = name_node.text if name_node is not None else "Sem_Nome"
        
        # Nome formatado (sem espaços e sem pontos) usado em todo o documento
        formatted_name = clean_text_standard(raw_name)
        
        desc_node = placemark.find('.//kml:SimpleData[@name="Description"]', namespace)
        description = desc_node.text if desc_node is not None else ""
        
        coords_node = placemark.find('.//kml:coordinates', namespace)
        lon, lat, alt = "N/A", "N/A", "N/A"
        if coords_node is not None and coords_node.text:
            c_list = coords_node.text.strip().split(',')
            if len(c_list) >= 3: lon, lat, alt = c_list[0], c_list[1], c_list[2]

        # --- DOC 1: FOTOS ---
        if gerar_fotos:
            if index > 0: doc_fotos.add_page_break()
            p_header = doc_fotos.add_paragraph()
            texto_cabecalho = f"{formatted_name} - {description}" if description else formatted_name
            run_h = p_header.add_run(texto_cabecalho)
            run_h.bold = True
            doc_fotos.add_paragraph(f"Latitude: {lat}")
            doc_fotos.add_paragraph(f"Longitude: {lon}")
            doc_fotos.add_paragraph(f"Altitude: {alt}")

        # --- DOC 2: TABELAS ---
        if gerar_tabela:
            if index % 2 == 0:
                if index > 0: doc_resumo.add_page_break()
                current_table = doc_resumo.add_table(rows=5, cols=4)
                current_table.style = 'Table Grid'
                current_table.autofit = False 
                for row in current_table.rows:
                    row.cells[0].width = Inches(0.8)
                    row.cells[1].width = row.cells[2].width = row.cells[3].width = Inches(3.06)
                current_table.rows[2].height = Inches(0.2) 
                start_row = 0 
            else:
                start_row = 3 

            cells_res = current_table.rows[start_row].cells
            run_name_res = cells_res[0].paragraphs[0].add_run(formatted_name)
            run_name_res.bold = True
            cells_res[1].text = f"Latitude: {lat}"
            cells_res[2].text = f"Longitude: {lon}"
            cells_res[3].text = f"Altitude: {alt}"
            
            for cell in cells_res:
                for p in cell.paragraphs:
                    for run in p.runs:
                        run.font.name = 'Arial'
                        run.font.size = Pt(11)
            current_table.rows[start_row + 1].height = Inches(3.2)

        # --- IMAGENS E PASTAS ---
        target_folder = os.path.join(output_dir, formatted_name)
        if not os.path.exists(target_folder): os.makedirs(target_folder)

        for simple_data in placemark.findall('.//kml:SimpleData[@name="pdfmaps_photos"]', namespace):
            if simple_data.text:
                images = re.findall(r'src=["\']([^"\']+)["\']', simple_data.text)
                new_html = ""
                for i, img_rel in enumerate(images, start=1):
                    src_p = os.path.join(temp_raw, img_rel)
                    if os.path.exists(src_p):
                        ext = os.path.splitext(img_rel)[1]
                        new_n = f"{formatted_name}_Imagem-{i:02d}{ext}"
                        dst_p = os.path.join(target_folder, new_n)
                        shutil.copy2(src_p, dst_p)
                        
                        if gerar_fotos:
                            doc_fotos.add_picture(dst_p, width=Inches(5.5))
                        new_html += f'<img src="{formatted_name}/{new_n}" /><br />'
                simple_data.text = new_html

        if name_node is not None: name_node.text = formatted_name

    tree.write(os.path.join(output_dir, "doc.kml"), encoding='utf-8', xml_declaration=True)
    if gerar_fotos:
        doc_fotos.save(os.path.join(output_dir, "Relatorio_Fotos_Completo.docx"))
    if gerar_tabela:
        doc_resumo.save(os.path.join(output_dir, "Relatorio_Resumo_Tabelas.docx"))
    
    shutil.rmtree(temp_raw)

# --- INTERFACE ---
def selecionar_arquivo():
    caminho = filedialog.askopenfilename(filetypes=[("Arquivos KMZ", "*.kmz")])
    entry_kmz.delete(0, tk.END); entry_kmz.insert(0, caminho)

def selecionar_pasta():
    caminho = filedialog.askdirectory()
    entry_destino.delete(0, tk.END); entry_destino.insert(0, caminho)

def executar_programa():
    kmz = entry_kmz.get()
    destino = entry_destino.get()
    f_fotos = var_fotos.get()
    f_tabela = var_tabela.get()

    if not kmz or not destino:
        messagebox.showwarning("Atenção", "Selecione o arquivo e o destino.")
        return

    try:
        process_kmz_logic(kmz, destino, f_fotos, f_tabela)
        messagebox.showinfo("Sucesso", "Processamento concluído!")
    except Exception as e:
        messagebox.showerror("Erro", f"Erro: {str(e)}")

root = tk.Tk()
root.title("Gerador de Relatórios KMZ - Criado por Luiz Zinevicius")
root.geometry("520x420")

tk.Label(root, text="Arquivo KMZ:", font=("Arial", 10)).pack(pady=(20, 0))
f1 = tk.Frame(root); f1.pack(pady=5)
entry_kmz = tk.Entry(f1, width=55); entry_kmz.pack(side=tk.LEFT, padx=5)
tk.Button(f1, text="...", command=selecionar_arquivo).pack(side=tk.LEFT)

tk.Label(root, text="Pasta de Destino:", font=("Arial", 10)).pack(pady=(15, 0))
f2 = tk.Frame(root); f2.pack(pady=5)
entry_destino = tk.Entry(f2, width=55); entry_destino.pack(side=tk.LEFT, padx=5)
tk.Button(f2, text="...", command=selecionar_pasta).pack(side=tk.LEFT)

var_fotos = tk.BooleanVar(value=True)
var_tabela = tk.BooleanVar(value=True)

tk.Label(root, text="Opções de Geração:", font=("Arial", 10, "bold")).pack(pady=(20, 5))
tk.Checkbutton(root, text="Gerar documento com as fotos", variable=var_fotos, font=("Arial", 10)).pack(anchor=tk.W, padx=60)
tk.Checkbutton(root, text="Gerar tabela de imagens (Resumo)", variable=var_tabela, font=("Arial", 10)).pack(anchor=tk.W, padx=60)

tk.Button(root, text="GERAR RELATÓRIOS", command=executar_programa, bg="#2196F3", fg="white", font=("Arial", 11, "bold"), height=2).pack(pady=25)

root.mainloop()