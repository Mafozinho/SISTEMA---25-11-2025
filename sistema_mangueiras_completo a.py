# sistema\_mangueiras\_completo.py

# Imports do sistema

import os
import sys
import sqlite3
import random
import string
import subprocess
from datetime import datetime

# Imports para interface gráfica

import tkinter as tk
from tkinter import messagebox, filedialog
import ttkbootstrap as tb
from ttkbootstrap.constants import \*

# Imports para manipulação de dados

import pandas as pd

# Imports para dashboard e gráficos

try:
import matplotlib.pyplot as plt
from matplotlib.backends.backend\_tkagg import FigureCanvasTkAgg
matplotlib\_available = True
except ImportError:
matplotlib\_available = False
print("Aviso: matplotlib não está instalado. Gráficos não estarão disponíveis.")

# Imports para geração de documentos

from docx import Document
from docx.shared import Pt
try:
from docx2pdf import convert
except ImportError:
print("Aviso: docx2pdf não está instalado. A conversão para PDF pode não funcionar.")
convert = None

# Imports para geração de QR codes e PDFs

import qrcode
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter

# Imports para manipulação de imagens (caso necessário)

try:
from PIL import Image
except ImportError:
print("Aviso: PIL/Pillow não está instalado. Algumas funcionalidades de imagem podem não funcionar.")
Image = None

# ---------------- Config -----------------

DB\_FILE = "mangueiras.db"
QR\_DIR = "qrcodes"
ETIQUETA\_DIR = "etiquetas"
CERT\_DIR = "certificados"
WORD\_TEMPLATE = "modelo\_certificado.docx"  # modelo com placeholders
SUMATRA\_PATH = r"C:\Program Files\SumatraPDF\SumatraPDF.exe"
PRINTER\_NAME = "ByLabel"

# ---------------- Funções de Organização de Pastas -----------------

def criar\_estrutura\_pastas(cliente, po, pts):
"""Cria estrutura de pastas organizada por cliente/PO/PTS"""
try:
\# Limpar nomes de pastas (remover caracteres inválidos)
cliente\_clean = "".join(c for c in cliente if c.isalnum() or c in (' ', '-', '_')).strip()
po\_clean = "".join(c for c in po if c.isalnum() or c in (' ', '-', '_')).strip()
pts\_clean = "".join(c for c in pts if c.isalnum() or c in (' ', '-', '\_')).strip()

```
    base_dirs = ['certificados', 'qr_codes', 'etiquetas']
    paths = {}
    
    for base_dir in base_dirs:
        path = os.path.join(base_dir, cliente_clean, po_clean, pts_clean)
        os.makedirs(path, exist_ok=True)
        paths[base_dir] = path
    
    return paths
except Exception as e:
    print(f"Erro ao criar estrutura de pastas: {e}")
    return None
```

def salvar\_arquivo\_organizado(tipo, cliente, po, pts, filename, conteudo=None, copiar\_de=None):
"""Salva arquivo na estrutura organizada"""
try:
paths = criar\_estrutura\_pastas(cliente, po, pts)
if not paths:
return None

```
    dest_path = os.path.join(paths[tipo], filename)
    
    if copiar_de and os.path.exists(copiar_de):
        import shutil
        shutil.copy2(copiar_de, dest_path)
    elif conteudo:
        with open(dest_path, 'wb') as f:
            f.write(conteudo)
            
    return dest_path
except Exception as e:
    print(f"Erro ao salvar arquivo organizado: {e}")
    return None
```

os.makedirs(QR\_DIR, exist\_ok=True)
os.makedirs(ETIQUETA\_DIR, exist\_ok=True)
os.makedirs(CERT\_DIR, exist\_ok=True)

# global root placeholder (será definido em montar\_interface)

root = None

# ---------------- Database ----------------

def get\_conn():
return sqlite3.connect(DB\_FILE)

def criar\_ou\_atualizar\_banco():
conn = get\_conn()
cur = conn.cursor()
\# Tabela registros
cur.execute("SELECT name FROM sqlite\_master WHERE type='table' AND name='registros'")
if cur.fetchone() is None:
cur.execute("""
CREATE TABLE registros (
id INTEGER PRIMARY KEY AUTOINCREMENT,
data\_iso TEXT,
mangueira\_tipo TEXT,
terminal\_1 TEXT,
terminal\_2 TEXT,
comprimento\_mm INTEGER,
norma TEXT,
cliente TEXT,
po TEXT,
nf TEXT,
pts TEXT UNIQUE,
cod\_mang\_montada TEXT,
responsavel\_teste TEXT,
data\_teste TEXT,
carta\_grafica\_path TEXT
)
""")
else:
\# Verificar e adicionar novos campos se não existirem
try:
cur.execute("ALTER TABLE registros ADD COLUMN responsavel\_teste TEXT")
except:
pass  # Campo já existe
try:
cur.execute("ALTER TABLE registros ADD COLUMN data\_teste TEXT")
except:
pass  # Campo já existe
try:
cur.execute("ALTER TABLE registros ADD COLUMN carta\_grafica\_path TEXT")
except:
pass  # Campo já existe
\# Tabela clientes
cur.execute("SELECT name FROM sqlite\_master WHERE type='table' AND name='clientes'")
if cur.fetchone() is None:
cur.execute("""
CREATE TABLE clientes (
id INTEGER PRIMARY KEY AUTOINCREMENT,
nome\_curto TEXT UNIQUE,
razao\_social TEXT
)
""")
\# Tabela mangueiras
cur.execute("SELECT name FROM sqlite\_master WHERE type='table' AND name='mangueiras'")
if cur.fetchone() is None:
cur.execute("""
CREATE TABLE mangueiras (
id INTEGER PRIMARY KEY AUTOINCREMENT,
codigo TEXT UNIQUE,
max\_pressao\_trabalho TEXT,
min\_pressao\_ruptura TEXT,
diametro TEXT,
min\_raio\_curvatura TEXT,
gama\_temperatura TEXT,
peso\_metro TEXT,
pressao\_teste TEXT
)
""")
conn.commit()
conn.close()

# ---------------- Helpers ----------------

def get\_clientes():
conn = get\_conn()
cur = conn.cursor()
cur.execute("SELECT nome\_curto FROM clientes ORDER BY nome\_curto ASC")
rows = \[r\[0] for r in cur.fetchall()]
conn.close()
return rows

def get\_mangueiras():
conn = get\_conn()
cur = conn.cursor()
cur.execute("SELECT codigo FROM mangueiras ORDER BY codigo ASC")
rows = \[r\[0] for r in cur.fetchall()]
conn.close()
return rows

def atualizar\_dropdowns(entries):
if 'cliente' in entries: entries\['cliente']\['values'] = get\_clientes()
if 'mangueira\_tipo' in entries: entries\['mangueira\_tipo']\['values'] = get\_mangueiras()

def gerar\_pts\_aleatorio(tamanho=8, prefixo="HP-"):
conn = get\_conn()
cur = conn.cursor()
while True:
sufixo = ''.join(random.choices(string.ascii\_uppercase + string.digits, k=tamanho))
codigo = f"{prefixo}{sufixo}"
cur.execute("SELECT 1 FROM registros WHERE pts = ?", (codigo,))
if cur.fetchone() is None:
conn.close()
return codigo

def gerar\_qrcode(pts\_code):
"""Gera QR code e salva na estrutura organizada"""
\# Obter informações do banco para organizar nas pastas corretas
conn = get\_conn()
cur = conn.cursor()
cur.execute("SELECT cliente, po FROM registros WHERE pts = ?", (pts\_code,))
result = cur.fetchone()
conn.close()

```
if result:
    cliente, po = result
    # Salvar na estrutura organizada
    filename = f"{pts_code}.png"
    filepath = salvar_arquivo_organizado('qr_codes', cliente, po, pts_code, filename)
    if filepath:
        img = qrcode.make(pts_code)
        img.save(filepath)
        return filepath

# Fallback para estrutura antiga se não encontrar no banco
filepath = os.path.join(QR_DIR, f"{pts_code}.png")
img = qrcode.make(pts_code)
img.save(filepath)
return filepath
```

# ---------------- Word Certificate with formatting ----------------

# Map placeholders to formatting: (font\_name, size\_pt, bold)

PLACEHOLDER\_FORMAT = {
"{CLIENTE}": ("Arial", 10, True),
"{PO}": ("Arial", 10, True),
"{PTS}": ("Arial", 10, True),
"{MANGUEIRA}": ("Arial", 10, False),
"{COD\_MANG\_MONTADA}": ("Arial", 10, True),
"{NF}": ("Arial", 10, True),
"{NORMA}": ("Arial", 10, False),
"{TERMINAL\_1}": ("Times New Roman", 10, False),
"{TERMINAL\_2}": ("Times New Roman", 10, False),
"{COMPRIMENTO\_MM}": ("Arial", 10, False)  # fallback
}

def aplicar\_formatacao\_run(run, placeholder):
fmt = PLACEHOLDER\_FORMAT.get(placeholder, ("Arial",10,False))
nome, tamanho, negrito = fmt
font = run.font
font.name = nome
font.size = Pt(tamanho)
font.bold = bool(negrito)
\# For Word to truly change font name sometimes requires setting run.\_element.rPr.rFonts - but run.font.name is usually enough.

def substituir\_e\_formatar\_doc(doc, placeholders):
"""
Substitui placeholders por valores e aplica formatação nos runs onde foi substituído.
placeholders: dict {placeholder: value}
"""
\# Paragraphs
for para in doc.paragraphs:
for run in list(para.runs):
text = run.text
for ph, val in placeholders.items():
if ph in text:
\# substitui todas ocorrências do placeholder no run
new\_text = text.replace(ph, str(val))
run.text = new\_text
aplicar\_formatacao\_run(run, ph)
\# update local text var if multiple placeholders in same run
text = run.text

```
# Tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for para in cell.paragraphs:
                for run in list(para.runs):
                    text = run.text
                    for ph, val in placeholders.items():
                        if ph in text:
                            new_text = text.replace(ph, str(val))
                            run.text = new_text
                            aplicar_formatacao_run(run, ph)
                            text = run.text
```

def gerar\_certificado\_word\_pdf(reg):
"""
Gera DOCX e tenta converter para PDF. Aplica formatação conforme PLACEHOLDER\_FORMAT.
Usa a nova estrutura de pastas organizada.
reg: dict com chaves: pts, data\_iso, mangueira\_tipo, terminal\_1, terminal\_2,
comprimento\_mm, norma, cliente, po, nf, cod\_mang\_montada, responsavel\_teste, data\_teste
"""
if not os.path.exists(WORD\_TEMPLATE):
messagebox.showwarning("Aviso de Certificado", f"Arquivo de modelo não encontrado: {WORD\_TEMPLATE}. Pulando geração de certificado.")
return None, None

```
conn = get_conn()
cur = conn.cursor()
cur.execute("SELECT razao_social FROM clientes WHERE nome_curto = ?", (reg.get('cliente',''),))
result = cur.fetchone()
cliente_full = result[0] if result else reg.get('cliente','')
cur.execute("SELECT * FROM mangueiras WHERE codigo = ?", (reg.get('mangueira_tipo',''),))
mg = cur.fetchone()
conn.close()

doc = Document(WORD_TEMPLATE)

placeholders = {
    "{PTS}": reg.get('pts',''),
    "{DATA}": reg.get('data_teste','').split(' ')[0] if reg.get('data_teste') else reg.get('data_iso','').split(' ')[0] if reg.get('data_iso') else datetime.now().date().isoformat(),
    "{MANGUEIRA}": reg.get('mangueira_tipo',''),
    "{TERMINAL_1}": reg.get('terminal_1',''),
    "{TERMINAL_2}": reg.get('terminal_2',''),
    "{COMPRIMENTO_MM}": str(reg.get('comprimento_mm','')),
    "{NORMA}": reg.get('norma',''),
    "{CLIENTE}": cliente_full,
    "{PO}": reg.get('po',''),
    "{NF}": reg.get('nf',''),
    "{COD_MANG_MONTADA}": reg.get('cod_mang_montada',''),
    "{RESPONSAVEL_TESTE}": reg.get('responsavel_teste',''),
    "{DATA_TESTE}": reg.get('data_teste','') if reg.get('data_teste') else reg.get('data_iso','') if reg.get('data_iso') else datetime.now().date().isoformat()
}
if not os.path.exists(WORD_TEMPLATE):
    messagebox.showwarning("Aviso de Certificado", f"Arquivo de modelo não encontrado: {WORD_TEMPLATE}. Pulando geração de certificado.")
    return None, None

conn = get_conn()
cur = conn.cursor()
cur.execute("SELECT razao_social FROM clientes WHERE nome_curto = ?", (reg.get('cliente',''),))
result = cur.fetchone()
cliente_full = result[0] if result else reg.get('cliente','')
cur.execute("SELECT * FROM mangueiras WHERE codigo = ?", (reg.get('mangueira_tipo',''),))
mg = cur.fetchone()
conn.close()

doc = Document(WORD_TEMPLATE)

placeholders = {
    "{PTS}": reg.get('pts',''),
    "{DATA}": reg.get('data_iso','').split(' ')[0] if reg.get('data_iso') else datetime.now().date().isoformat(),
    "{MANGUEIRA}": reg.get('mangueira_tipo',''),
    "{TERMINAL_1}": reg.get('terminal_1',''),
    "{TERMINAL_2}": reg.get('terminal_2',''),
    "{COMPRIMENTO_MM}": str(reg.get('comprimento_mm','')),
    "{NORMA}": reg.get('norma',''),
    "{CLIENTE}": cliente_full,
    "{PO}": reg.get('po',''),
    "{NF}": reg.get('nf',''),
    "{COD_MANG_MONTADA}": reg.get('cod_mang_montada','')
}

# include mangueira details if exist
if mg:
    placeholders.update({
        "{MAX_PRESSAO_TRABALHO}": mg[2] if len(mg)>2 else '',
        "{MIN_PRESSAO_RUPTURA}": mg[3] if len(mg)>3 else '',
        "{DIAMETRO}": mg[4] if len(mg)>4 else '',
        "{MIN_RAIO_CURVATURA}": mg[5] if len(mg)>5 else '',
        "{GAMA_TEMPERATURA}": mg[6] if len(mg)>6 else '',
        "{PESO_POR_METRO}": mg[7] if len(mg)>7 else '',
        "{PRESSAO_TESTE}": mg[8] if len(mg)>8 else ''
    })

# Substitui e aplica formatação
substituir_e_formatar_doc(doc, placeholders)

# Usar nova estrutura de pastas organizada
cliente = reg.get('cliente', '')
po = reg.get('po', '')
pts = reg.get('pts', '')

# Salvar DOCX na estrutura organizada
word_filename = f"{pts}_certificado.docx"
word_path = salvar_arquivo_organizado('certificados', cliente, po, pts, word_filename)

if word_path:
    doc.save(word_path)
    
    # Tentar converter para PDF
    pdf_filename = f"{pts}_certificado.pdf"
    pdf_path = salvar_arquivo_organizado('certificados', cliente, po, pts, pdf_filename)
    
    try:
        if convert is not None and word_path and pdf_path:
            # Converter usando docx2pdf
            convert(word_path, pdf_path)
            messagebox.showinfo("Sucesso", f"Certificado gerado com sucesso!\nDOCX: {word_path}\nPDF: {pdf_path}")
        else:
            # Fallback: criar PDF básico com reportlab
            pdf_path = criar_pdf_certificado_alternativo(word_path, pdf_path, placeholders)
            if pdf_path:
                messagebox.showinfo("Sucesso", f"Certificado gerado com sucesso!\nDOCX: {word_path}\nPDF: {pdf_path}")
            else:
                messagebox.showwarning("Aviso", f"Certificado DOCX gerado, mas não foi possível criar PDF.\nDOCX: {word_path}")
    except Exception as e:
        messagebox.showwarning("Aviso de Conversão", f"Não foi possível converter DOCX para PDF. Erro: {e}\nDOCX salvo em: {word_path}")
        pdf_path = None
else:
    messagebox.showerror("Erro", "Não foi possível salvar o certificado na estrutura de pastas.")
    return None, None

return word_path, pdf_path
```

def criar\_pdf\_certificado\_alternativo(word\_path, pdf\_path, placeholders):
"""Cria um PDF básico quando docx2pdf não está disponível"""
try:
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer

```
    # Criar documento PDF
    doc = SimpleDocTemplate(pdf_path, pagesize=A4)
    styles = getSampleStyleSheet()
    story = []
    
    # Título
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=18,
        spaceAfter=30,
        alignment=1  # Center
    )
    
    story.append(Paragraph("CERTIFICADO DE TESTE", title_style))
    story.append(Spacer(1, 20))
    
    # Dados do certificado
    dados_cert = [
        f"PTS: {placeholders.get('{PTS}', '')}",
        f"Data do Teste: {placeholders.get('{DATA_TESTE}', placeholders.get('{DATA}', ''))}",
        f"Mangueira: {placeholders.get('{MANGUEIRA}', '')}",
        f"Cliente: {placeholders.get('{CLIENTE}', '')}",
        f"PO: {placeholders.get('{PO}', '')}",
        f"NF: {placeholders.get('{NF}', '')}",
        f"Terminal 1: {placeholders.get('{TERMINAL_1}', '')}",
        f"Terminal 2: {placeholders.get('{TERMINAL_2}', '')}",
        f"Comprimento: {placeholders.get('{COMPRIMENTO_MM}', '')} mm",
        f"Norma: {placeholders.get('{NORMA}', '')}",
        f"Responsável pelo Teste: {placeholders.get('{RESPONSAVEL_TESTE}', '')}",
        f"Código Montada: {placeholders.get('{COD_MANG_MONTADA}', '')}"
    ]
    
    for dado in dados_cert:
        story.append(Paragraph(dado, styles['Normal']))
        story.append(Spacer(1, 10))
    
    doc.build(story)
    return pdf_path
    
except Exception as e:
    print(f"Erro ao criar PDF alternativo: {e}")
    return None
```

# ---------------- Etiqueta PDF ----------------

def gerar\_etiqueta\_pdf(reg):
"""Gera etiqueta PDF e salva na estrutura organizada"""
pts = reg\['pts']
cliente = reg.get('cliente', '')
po = reg.get('po', '')

```
# Criar PDF na estrutura organizada
filename = f"{pts}_etiqueta.pdf"
arquivo = salvar_arquivo_organizado('etiquetas', cliente, po, pts, filename)

if not arquivo:
    # Fallback para estrutura antiga
    arquivo = os.path.join(ETIQUETA_DIR, f"{pts}_etiqueta.pdf")

width, height = (200,100)
c = canvas.Canvas(arquivo, pagesize=(width,height))
c.setFont("Helvetica-Bold",10)
c.drawString(8,80,f"PTS: {pts}")
c.drawString(8,65,f"Cliente: {reg.get('cliente','')}")
c.drawString(8,50,f"PO: {reg.get('po','')}")
c.drawString(8,35,f"NF: {reg.get('nf','')}")
qr_path = os.path.join(QR_DIR,f"{pts}.png")
if os.path.exists(qr_path):
    try:
        c.drawImage(qr_path,150,25,width=40,height=40)
    except Exception:
        pass
c.save()
return arquivo
```

# ---------------- Impressão Sumatra (múltiplas cópias suportadas) ----------------

def imprimir\_pdf\_sumatra(pdf\_path, printer\_name=PRINTER\_NAME, copies=1):
if not os.path.exists(SUMATRA\_PATH):
raise FileNotFoundError(f"SumatraPDF não encontrado no caminho configurado: {SUMATRA\_PATH}")
\# Simples e robusto: executa a impressão tantas vezes quanto 'copies'.
for i in range(max(1, int(copies))):
subprocess.run(\[SUMATRA\_PATH, "-print-to", printer\_name, "-silent", pdf\_path], check=False)

# ---------------- DB operations ----------------

def salvar\_registro(mangueira\_tipo, terminal\_1, terminal\_2, comprimento\_mm, norma, cliente, po, nf, cod\_mang\_montada='',
responsavel\_teste='', data\_teste='', carta\_grafica\_path=None,
gerar\_cert=True, gerar\_qr=True, gerar\_etiqueta=True, imprimir=False):
"""
Salva novo registro com novos campos obrigatórios e opções de geração de documentos
"""
try:
comprimento\_mm = int(comprimento\_mm)
except ValueError:
raise ValueError("Comprimento deve ser um número inteiro.")

```
# Validar campos obrigatórios novos
if not responsavel_teste:
    raise ValueError("Responsável pelo Teste é obrigatório.")
if not data_teste:
    raise ValueError("Data do Teste é obrigatória.")

pts = gerar_pts_aleatorio()
data_iso = datetime.now().isoformat(sep=' ', timespec='seconds')
conn = get_conn()
cur = conn.cursor()
cur.execute("""INSERT INTO registros 
    (data_iso,mangueira_tipo,terminal_1,terminal_2,comprimento_mm,norma,cliente,po,nf,pts,cod_mang_montada,responsavel_teste,data_teste,carta_grafica_path)
    VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
    (data_iso,mangueira_tipo,terminal_1,terminal_2,comprimento_mm,norma,cliente,po,nf,pts,cod_mang_montada,responsavel_teste,data_teste,carta_grafica_path))
conn.commit()
conn.close()

reg = {'pts': pts,'mangueira_tipo': mangueira_tipo,'terminal_1': terminal_1,'terminal_2': terminal_2,
       'comprimento_mm': comprimento_mm,'norma': norma,'cliente': cliente,'po': po,'nf': nf,
       'cod_mang_montada': cod_mang_montada,'data_iso': data_iso,
       'responsavel_teste': responsavel_teste, 'data_teste': data_teste, 'carta_grafica_path': carta_grafica_path}

# Gerar documentos conforme opções selecionadas
if gerar_qr:
    gerar_qrcode(pts)

if gerar_etiqueta:
    etiqueta_pdf_path = gerar_etiqueta_pdf(reg)
    if imprimir and etiqueta_pdf_path:
        try:
            imprimir_pdf_sumatra(etiqueta_pdf_path)
        except Exception as e:
            messagebox.showwarning("Aviso de Impressão", f"Falha na impressão da etiqueta (SumatraPDF/Impressora): {e}")

if gerar_cert:
    gerar_certificado_word_pdf(reg)

return pts

# ---------------- Funções de Dashboard e Relatórios -----------------
def criar_dashboard_frame(parent):
    """Cria o frame principal do dashboard com indicadores e gráficos"""
    dashboard_frame = tb.LabelFrame(parent, text="📊 Dashboard & Relatórios", padding=20)
    
    # Frame para indicadores
    indicadores_frame = tb.LabelFrame(dashboard_frame, text="Indicadores Mensais", padding=15)
    indicadores_frame.pack(fill="x", pady=(0, 20))
    
    # Obter dados do banco
    conn = get_conn()
    cur = conn.cursor()
    
    # Total de PTS no mês atual
    cur.execute("""
        SELECT COUNT(*) FROM registros 
        WHERE strftime('%Y-%m', data_iso) = strftime('%Y-%m', 'now')
    """)
    pts_mes = cur.fetchone()[0]
    
    # Total de clientes únicos no mês
    cur.execute("""
        SELECT COUNT(DISTINCT cliente) FROM registros 
        WHERE strftime('%Y-%m', data_iso) = strftime('%Y-%m', 'now')
    """)
    clientes_mes = cur.fetchone()[0]
    
    # Total geral de registros
    cur.execute("SELECT COUNT(*) FROM registros")
    total_registros = cur.fetchone()[0]
    
    # Top 5 clientes
    cur.execute("""
        SELECT cliente, COUNT(*) as total 
        FROM registros 
        GROUP BY cliente 
        ORDER BY total DESC 
        LIMIT 5
    """)
    top_clientes = cur.fetchall()
    
    conn.close()
    
    # Criar labels dos indicadores
    row = 0
    tb.Label(indicadores_frame, text=f"PTS no Mês Atual:", font=("Arial", 12, "bold")).grid(row=row, column=0, sticky="w", padx=10, pady=5)
    tb.Label(indicadores_frame, text=str(pts_mes), font=("Arial", 14), bootstyle=SUCCESS).grid(row=row, column=1, sticky="w", padx=10, pady=5)
    
    row += 1
    tb.Label(indicadores_frame, text=f"Clientes Únicos no Mês:", font=("Arial", 12, "bold")).grid(row=row, column=0, sticky="w", padx=10, pady=5)
    tb.Label(indicadores_frame, text=str(clientes_mes), font=("Arial", 14), bootstyle=INFO).grid(row=row, column=1, sticky="w", padx=10, pady=5)
    
    row += 1
    tb.Label(indicadores_frame, text=f"Total de Registros:", font=("Arial", 12, "bold")).grid(row=row, column=0, sticky="w", padx=10, pady=5)
    tb.Label(indicadores_frame, text=str(total_registros), font=("Arial", 14), bootstyle=PRIMARY).grid(row=row, column=1, sticky="w", padx=10, pady=5)
    
    # Top clientes
    row += 1
    tb.Label(indicadores_frame, text="Top 5 Clientes:", font=("Arial", 12, "bold")).grid(row=row, column=0, sticky="w", padx=10, pady=(10,5))
    
    for i, (cliente, total) in enumerate(top_clientes):
        tb.Label(indicadores_frame, text=f"{i+1}. {cliente}: {total} registros").grid(row=row+i+1, column=0, columnspan=2, sticky="w", padx=25, pady=2)
    
    # Frame para gráficos
    graficos_frame = tb.LabelFrame(dashboard_frame, text="Gráficos", padding=15)
    graficos_frame.pack(fill="both", expand=True)
    
    if matplotlib_available:
        try:
            # Gráfico de barras - Produção por mês
            conn = get_conn()
            cur = conn.cursor()
            cur.execute("""
                SELECT strftime('%Y-%m', data_iso) as mes, COUNT(*) as total 
                FROM registros 
                WHERE data_iso >= date('now', '-12 months')
                GROUP BY mes 
                ORDER BY mes
            """)
            dados_mensais = cur.fetchall()
            conn.close()
            
            if dados_mensais:
                meses = [row[0] for row in dados_mensais]
                totais = [row[1] for row in dados_mensais]
                
                fig, ax = plt.subplots(figsize=(10, 4))
                ax.bar(meses, totais, color='steelblue', alpha=0.7)
                ax.set_xlabel('Mês')
                ax.set_ylabel('Quantidade de PTS')
                ax.set_title('Produção de PTS nos Últimos 12 Meses')
                ax.tick_params(axis='x', rotation=45)
                
                # Integrar com Tkinter
                canvas = FigureCanvasTkAgg(fig, master=graficos_frame)
                canvas.draw()
                canvas.get_tk_widget().pack(fill="both", expand=True, pady=10)
            else:
                tb.Label(graficos_frame, text="Nenhum dado disponível para gráficos", font=("Arial", 12)).pack(pady=20)
                
        except Exception as e:
            tb.Label(graficos_frame, text=f"Erro ao criar gráficos: {str(e)}", font=("Arial", 12), bootstyle=DANGER).pack(pady=20)
    else:
        tb.Label(graficos_frame, text="Matplotlib não está instalado. Instale com: pip install matplotlib", font=("Arial", 12), bootstyle=WARNING).pack(pady=20)
    
    # Botão de exportação
    def exportar_relatorio():
        try:
            conn = get_conn()
            df = pd.read_sql_query("""
                SELECT 
                    strftime('%Y-%m', data_iso) as mes,
                    cliente,
                    COUNT(*) as total_pts
                FROM registros 
                WHERE data_iso >= date('now', '-12 months')
                GROUP BY mes, cliente
                ORDER BY mes, total_pts DESC
            """, conn)
            conn.close()
            
            if not df.empty:
                filename = filedialog.asksaveasfilename(
                    defaultextension=".xlsx",
                    filetypes=[("Excel files", "*.xlsx")],
                    title="Salvar Relatório de Produção"
                )
                if filename:
                    df.to_excel(filename, index=False)
                    messagebox.showinfo("Sucesso", f"Relatório exportado com sucesso!\n{filename}")
            else:
                messagebox.showwarning("Aviso", "Nenhum dado disponível para exportação")
                
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao exportar relatório: {str(e)}")
    
    tb.Button(dashboard_frame, text="📊 Exportar Relatório Excel", command=exportar_relatorio, bootstyle=SUCCESS).pack(pady=10)
    
    return dashboard_frame
```

def salvar\_cliente(nome\_curto, razao\_social, atualizar\_tree\_clientes):
if not nome\_curto or not razao\_social: return
conn = get\_conn()
cur = conn.cursor()
try:
cur.execute("INSERT INTO clientes(nome\_curto,razao\_social) VALUES (?,?)",(nome\_curto,razao\_social))
conn.commit()
messagebox.showinfo("Sucesso","Cliente salvo!")
atualizar\_tree\_clientes()
except sqlite3.IntegrityError:
messagebox.showwarning("Aviso","Nome curto já existe!")
conn.close()

def salvar\_mangueira(dados, atualizar\_tree\_mangueiras):
if not dados\[0]: return
conn = get\_conn()
cur = conn.cursor()
try:
cur.execute("""INSERT INTO mangueiras(codigo,max\_pressao\_trabalho,min\_pressao\_ruptura,diametro,min\_raio\_curvatura,gama\_temperatura,peso\_metro,pressao\_teste)
VALUES (?,?,?,?,?,?,?,?)""",dados)
conn.commit()
messagebox.showinfo("Sucesso","Mangueira salva!")
atualizar\_tree\_mangueiras()
except sqlite3.IntegrityError:
messagebox.showwarning("Aviso","Código já existe!")
conn.close()

def exportar\_tabela\_excel(tabela):
conn = get\_conn()
df = pd.read\_sql(f"SELECT \* FROM {tabela}", conn)
conn.close()
if df.empty:
messagebox.showwarning("Aviso", "Tabela vazia!")
return
path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=\[("Excel files","\*.xlsx")])
if path:
df.to\_excel(path, index=False)
messagebox.showinfo("Sucesso", f"Tabela {tabela} exportada!")

def exportar\_selecionados\_excel(tree, tabela):
sel = tree.selection()
if not sel:
messagebox.showwarning("Aviso","Nenhum item selecionado!")
return
conn = get\_conn()
ids = \[tree.item(s)\['values']\[0] for s in sel]
df = pd.read\_sql(f"SELECT \* FROM {tabela} WHERE id IN ({','.join(\['?']*len(ids))})", conn, params=ids)
conn.close()
if df.empty: return
path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=\[("Excel files","*.xlsx")])
if path:
df.to\_excel(path, index=False)
messagebox.showinfo("Sucesso","Itens selecionados exportados!")

# ---------------- Função global de edição (solicitada) ----------------

def editar\_item(tree, tabela, event=None):
global root
sel = tree.selection()
if not sel:
\# Permite que o botão de editar funcione se selecionou a linha, mas o duplo clique ignora.
if event:
return
messagebox.showwarning("Aviso", "Selecione um item para editar.")
return

```
# Pega apenas o primeiro item selecionado para edição
item = tree.item(sel[0])['values']
item_id = item[0]

# Cria um dicionário com os dados do registro (usando as chaves do DB para facilitar)
reg_data = {}
if tabela == "registros":
    reg_data = {
        'id': item[0], 'data_iso': item[1], 'mangueira_tipo': item[2],
        'terminal_1': item[3], 'terminal_2': item[4], 'comprimento_mm': item[5],
        'norma': item[6], 'cliente': item[7], 'po': item[8], 'nf': item[9],
        'pts': item[10], 'cod_mang_montada': item[11] if len(item) > 11 else ''
    }
elif tabela == "clientes":
    reg_data = {'id': item[0], 'nome_curto': item[1], 'razao_social': item[2]}
elif tabela == "mangueiras":
    reg_data = {
        'id': item[0],
        'codigo': item[1],
        'max_pressao_trabalho': item[2] if len(item) > 2 else '',
        'min_pressao_ruptura': item[3] if len(item) > 3 else '',
        'diametro': item[4] if len(item) > 4 else '',
        'min_raio_curvatura': item[5] if len(item) > 5 else '',
        'gama_temperatura': item[6] if len(item) > 6 else '',
        'peso_metro': item[7] if len(item) > 7 else '',
        'pressao_teste': item[8] if len(item) > 8 else ''
    }

pop = tb.Toplevel(root)
pop.title(f"Editar {tabela[:-1].capitalize()}")
pop.geometry("500x550" if tabela == "registros" else "500x340")
pop.transient(root)
pop.grab_set()

entries_pop = {}

if tabela == "registros":
    campos_edicao = {
        "Mangueira": ('mangueira_tipo', get_mangueiras()),
        "Terminal 1": ('terminal_1', None),
        "Terminal 2": ('terminal_2', None),
        "Comprimento mm": ('comprimento_mm', None),
        "Norma": ('norma', None),
        "Cliente": ('cliente', get_clientes()),
        "PO": ('po', None),
        "NF": ('nf', None),
        "Cód Mang Montada": ('cod_mang_montada', None)
    }

    row_num = 0

    # PTS read-only
    tb.Label(pop, text="PTS (Não Editável)", bootstyle=PRIMARY).grid(row=row_num, column=0, padx=6, pady=4, sticky="w")
    e_pts = tb.Entry(pop, width=40, state='readonly')
    e_pts.grid(row=row_num, column=1, padx=6, pady=4)
    e_pts.config(state='normal')
    e_pts.insert(0, reg_data.get('pts', ''))
    e_pts.config(state='readonly')
    row_num += 1

    # Campos editáveis
    for label_text, (key_db, values) in campos_edicao.items():
        tb.Label(pop, text=label_text).grid(row=row_num, column=0, padx=6, pady=4, sticky="w")
        if values is not None:
            e = tb.Combobox(pop, values=values, width=40)
            e.set(str(reg_data.get(key_db, '')))
        else:
            e = tb.Entry(pop, width=40)
            e.insert(0, str(reg_data.get(key_db, '')))
        e.grid(row=row_num, column=1, padx=6, pady=4)
        entries_pop[key_db] = e
        row_num += 1

    def salvar_pop():
        conn = get_conn()
        cur = conn.cursor()
        try:
            comprimento = int(entries_pop["Comprimento mm"].get())
        except ValueError:
            messagebox.showwarning("Erro", "Comprimento deve ser um número inteiro.")
            conn.close()
            return

        try:
            cur.execute("""UPDATE registros SET 
                            mangueira_tipo=?, terminal_1=?, terminal_2=?, comprimento_mm=?, 
                            norma=?, cliente=?, po=?, nf=?, cod_mang_montada=? 
                        WHERE id=?""",
                        (entries_pop["Mangueira"].get(),
                         entries_pop["Terminal 1"].get(),
                         entries_pop["Terminal 2"].get(),
                         comprimento,
                         entries_pop["Norma"].get(),
                         entries_pop["Cliente"].get(),
                         entries_pop["PO"].get(),
                         entries_pop["NF"].get(),
                         entries_pop["Cód Mang Montada"].get(),
                         item_id))
            conn.commit()
            messagebox.showinfo("Sucesso", "Registro atualizado!")

            # Regenera Certificado/QR/Etiqueta
            reg_atualizado = {k: entries_pop[k].get() for k in entries_pop.keys()}
            reg_atualizado['pts'] = reg_data.get('pts', '')
            reg_atualizado['data_iso'] = reg_data.get('data_iso', datetime.now().isoformat(sep=' ', timespec='seconds'))
            reg_atualizado['comprimento_mm'] = comprimento
            try:
                gerar_qrcode(reg_atualizado['pts'])
                gerar_etiqueta_pdf(reg_atualizado)
                gerar_certificado_word_pdf(reg_atualizado)
            except Exception as ex:
                messagebox.showwarning("Aviso", f"Falha ao regenerar QR/Etiqueta/Certificado: {ex}")

            try:
                carregar_treeview()
            except Exception:
                pass

            pop.destroy()
        except Exception as e:
            messagebox.showerror("Erro ao Salvar", str(e))
        finally:
            conn.close()

    # Frame botões
    btn_frame_pop = tb.Frame(pop)
    btn_frame_pop.grid(row=row_num, column=0, columnspan=2, pady=10)

    tb.Button(btn_frame_pop, text="💾 Salvar", bootstyle=SUCCESS, command=salvar_pop).pack(side="left", padx=10)

    # Reimprimir -> abre pop com escolha de quantidade
    tb.Button(btn_frame_pop, text="🖨️ Reimprimir Etiqueta", bootstyle=WARNING,
              command=lambda: abrir_pop_impressao(reg_data)).pack(side="left", padx=10)

    # Excluir
    tb.Button(btn_frame_pop, text="❌ Excluir", bootstyle=DANGER,
              command=lambda: excluir_item(tree, tabela, item_id, pop_up=pop)).pack(side="left", padx=10)

elif tabela == "clientes":
    campos = ("Nome Curto","Razão Social")
    dados_iniciais = (reg_data.get('nome_curto',''), reg_data.get('razao_social',''))

    for i,c in enumerate(campos):
        tb.Label(pop,text=c).grid(row=i,column=0,padx=6,pady=4,sticky="w")
        e = tb.Entry(pop,width=40)
        e.grid(row=i,column=1,padx=6,pady=4)
        e.insert(0,str(dados_iniciais[i]))
        entries_pop[c] = e

    def salvar_pop():
        conn = get_conn()
        cur = conn.cursor()
        try:
            cur.execute("UPDATE clientes SET nome_curto=?,razao_social=? WHERE id=?",
                        (entries_pop["Nome Curto"].get(),entries_pop["Razão Social"].get(),item_id))
            conn.commit()
            messagebox.showinfo("Sucesso", "Cliente atualizado!")
            try:
                carregar_treeview_clientes()
            except Exception:
                pass
            pop.destroy()
        except sqlite3.IntegrityError:
            messagebox.showwarning("Aviso","Nome curto já existe!")
        except Exception as e:
            messagebox.showerror("Erro ao Salvar", str(e))
        finally:
            conn.close()

    btn_frame_pop = tb.Frame(pop)
    btn_frame_pop.grid(row=len(campos),column=0,columnspan=2,pady=10)

    tb.Button(btn_frame_pop,text="💾 Salvar",bootstyle=SUCCESS,command=salvar_pop).pack(side="left",padx=10)
    tb.Button(btn_frame_pop,text="❌ Excluir",bootstyle=DANGER,
                  command=lambda: excluir_item(tree, tabela, item_id, pop_up=pop)).pack(side="left",padx=10)

elif tabela == "mangueiras":
    campos = ("Código","Max Pressão Trabalho","Min Pressão Ruptura","Diâmetro","Min Raio Curvatura","Gama Temperatura","Peso/Metro","Pressão Teste")
    dados_iniciais = (
        reg_data.get('codigo',''),
        reg_data.get('max_pressao_trabalho',''),
        reg_data.get('min_pressao_ruptura',''),
        reg_data.get('diametro',''),
        reg_data.get('min_raio_curvatura',''),
        reg_data.get('gama_temperatura',''),
        reg_data.get('peso_metro',''),
        reg_data.get('pressao_teste','')
    )

    for i,c in enumerate(campos):
        tb.Label(pop,text=c).grid(row=i,column=0,padx=6,pady=4,sticky="w")
        e = tb.Entry(pop,width=40)
        e.grid(row=i,column=1,padx=6,pady=4)
        e.insert(0,str(dados_iniciais[i]))
        entries_pop[c] = e

    def salvar_pop():
        conn = get_conn()
        cur = conn.cursor()
        try:
            dados_update = tuple(entries_pop[c].get() for c in campos) + (item_id,)
            cur.execute("""UPDATE mangueiras SET codigo=?,max_pressao_trabalho=?,min_pressao_ruptura=?,diametro=?,min_raio_curvatura=?,gama_temperatura=?,peso_metro=?,pressao_teste=? WHERE id=?""",
                         dados_update)
            conn.commit()
            messagebox.showinfo("Sucesso", "Mangueira atualizada!")
            try:
                carregar_treeview_mangueiras()
            except Exception:
                pass
            pop.destroy()
        except sqlite3.IntegrityError:
            messagebox.showwarning("Aviso","Código já existe!")
        except Exception as e:
            messagebox.showerror("Erro ao Salvar", str(e))
        finally:
            conn.close()

    btn_frame_pop = tb.Frame(pop)
    btn_frame_pop.grid(row=len(campos),column=0,columnspan=2,pady=10)

    tb.Button(btn_frame_pop,text="💾 Salvar",bootstyle=SUCCESS,command=salvar_pop).pack(side="left",padx=10)
    tb.Button(btn_frame_pop,text="❌ Excluir",bootstyle=DANGER,
                  command=lambda: excluir_item(tree, tabela, item_id, pop_up=pop)).pack(side="left",padx=10)

pop.protocol("WM_DELETE_WINDOW", lambda: (pop.grab_release(), pop.destroy()))
pop.wait_window()
```

# ---------------- Montar interface (contém as treeviews e funções locais) ----------------

def montar\_interface():
global root
criar\_ou\_atualizar\_banco()

```
root = tb.Window(themename="superhero")
root.title("Sistema Mangueiras PTS - HP")
root.geometry("1400x900")

tabControl = tb.Notebook(root)
tabControl.pack(expand=1,fill="both")

# ---------------- Variáveis e Funções de Callback (Definidas dentro de montar_interface) ----------------

tree_pts, tree_clientes, tree_mang = None, None, None
entries = {}
filters = {}
imprimir_var = tb.BooleanVar(value=False)
pts_cert_combo = None
pts_qr_combo = None

# Funções de Atualização das Treeviews
def carregar_treeview():
    nonlocal tree_pts, filters
    if not tree_pts: return
    for row in tree_pts.get_children(): tree_pts.delete(row)
    conn = get_conn()
    cur = conn.cursor()
    query = "SELECT id,data_iso,mangueira_tipo,terminal_1,terminal_2,comprimento_mm,norma,cliente,po,nf,pts,cod_mang_montada,responsavel_teste,data_teste FROM registros"
    filtros = []
    params = []
    for k,e in filters.items():
        v = e.get().strip()
        if v: filtros.append(f"{k} LIKE ?"); params.append(f"%{v}%")
    if filtros: query += " WHERE " + " AND ".join(filtros)
    query += " ORDER BY id DESC"
    cur.execute(query,params)
    for r in cur.fetchall(): tree_pts.insert("", "end", values=r)
    conn.close()
    atualizar_pts_comboboxes()

def limpar_filtros():
    nonlocal filters
    for e in filters.values(): e.delete(0,"end")
    carregar_treeview()

def carregar_treeview_clientes():
    nonlocal tree_clientes, entries
    if not tree_clientes: return
    for row in tree_clientes.get_children(): tree_clientes.delete(row)
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("SELECT * FROM clientes ORDER BY nome_curto ASC")
    for r in cur.fetchall(): tree_clientes.insert("", "end", values=r)
    conn.close()
    atualizar_dropdowns(entries)

def carregar_treeview_mangueiras():
    nonlocal tree_mang, entries
    if not tree_mang: return
    for row in tree_mang.get_children(): tree_mang.delete(row)
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("SELECT * FROM mangueiras ORDER BY codigo ASC")
    for r in cur.fetchall(): tree_mang.insert("", "end", values=r)
    conn.close()
    atualizar_dropdowns(entries)

def atualizar_pts_comboboxes():
    nonlocal pts_cert_combo, pts_qr_combo
    if not pts_cert_combo or not pts_qr_combo: return
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("SELECT pts FROM registros ORDER BY pts DESC")
    pts_list = [r[0] for r in cur.fetchall()]
    conn.close()
    pts_cert_combo['values'] = pts_list
    pts_qr_combo['values'] = pts_list

# FUNÇÕES CRÍTICAS
def excluir_item(tree, tabela, item_id, pop_up=None):
    """Função unificada para exclusão, agora com confirmação e fechamento opcional do pop-up."""
    if not messagebox.askyesno("Confirmar Exclusão", f"Deseja realmente excluir o item ID {item_id} da tabela '{tabela}'? Esta ação é irreversível."):
        return

    conn = get_conn()
    cur = conn.cursor()

    try:
        cur.execute(f"DELETE FROM {tabela} WHERE id=?",(item_id,))
        conn.commit()
        messagebox.showinfo("Sucesso", f"Item excluído da tabela '{tabela}' com sucesso.")
        if pop_up:
            try:
                pop_up.grab_release()
            except Exception:
                pass
            try:
                pop_up.destroy()
            except Exception:
                pass
    except Exception as e:
        messagebox.showerror("Erro na Exclusão", f"Falha ao excluir item: {e}")
    finally:
        conn.close()

    if tabela=="registros": carregar_treeview()
    elif tabela=="clientes": carregar_treeview_clientes()
    elif tabela=="mangueiras": carregar_treeview_mangueiras()

# Funções para abrir arquivos
def abrir_certificado(pts,tipo="word"):
    if not pts: return
    if tipo=="word": path = os.path.join(CERT_DIR,f"{pts}_certificado.docx")
    else: path = os.path.join(CERT_DIR,f"{pts}_certificado.pdf")
    if os.path.exists(path):
        try:
            os.startfile(path)
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível abrir o arquivo: {e}")
    else:
        messagebox.showwarning("Aviso","Certificado não encontrado! Verifique se ele foi gerado.")

def abrir_qr(pts):
    if not pts: return
    path = os.path.join(QR_DIR,f"{pts}.png")
    if os.path.exists(path):
        try:
            os.startfile(path)
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível abrir o arquivo: {e}")
    else:
        messagebox.showwarning("Aviso","QR code não encontrado!")

def abrir_etiqueta(pts):
    if not pts: return
    path = os.path.join(ETIQUETA_DIR,f"{pts}_etiqueta.pdf")
    if os.path.exists(path):
        try:
            os.startfile(path)
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível abrir o arquivo: {e}")
    else:
        messagebox.showwarning("Aviso","Etiqueta não encontrada!")

def abrir_pop_impressao(reg):
    """Abre pop-up para escolher quantidade de cópias e imprimir etiquetas (usado no pop-up de edição)."""
    if not reg or 'pts' not in reg:
        messagebox.showwarning("Aviso", "Dados insuficientes para reimpressão.")
        return

    pop_print = tb.Toplevel(root)
    pop_print.title("Reimprimir Etiqueta")
    pop_print.geometry("320x130")
    pop_print.transient(root)
    pop_print.grab_set()

    tb.Label(pop_print, text=f"PTS: {reg.get('pts','')}", bootstyle=PRIMARY).pack(pady=(8,4))
    frame_q = tb.Frame(pop_print)
    frame_q.pack(pady=6)
    tb.Label(frame_q, text="Quantidade de cópias:").grid(row=0, column=0, padx=6)
    qtd_var = tb.IntVar(value=1)
    # Spinbox com limites
    sb = tb.Spinbox(frame_q, from_=1, to=100, textvariable=qtd_var, width=6)
    sb.grid(row=0, column=1, padx=6)

    def do_print():
        try:
            gerar_qrcode(reg['pts'])
            etiqueta = gerar_etiqueta_pdf(reg)
            copies = int(qtd_var.get())
            try:
                imprimir_pdf_sumatra(etiqueta, copies=copies)
                messagebox.showinfo("Impressão", f"Etiqueta enviada para a impressora ({copies} cópias).")
            except FileNotFoundError as fnf:
                messagebox.showwarning("Aviso de Impressão", f"SumatraPDF não encontrado: {fnf}")
            except Exception as e:
                messagebox.showwarning("Aviso de Impressão", f"Erro ao imprimir: {e}")
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao reimprimir etiqueta: {e}")
        finally:
            try:
                pop_print.grab_release()
            except Exception:
                pass
            pop_print.destroy()

    tb.Button(pop_print, text="🖨️ Imprimir", bootstyle=SUCCESS, command=do_print).pack(pady=(4,8))

def gerar_click():
    nonlocal entries, imprimir_var

    try:
        comprimento = entries['comprimento_mm'].get().strip()
        if not comprimento:
            raise ValueError("O campo 'Comprimento mm' é obrigatório.")
        int(comprimento)

        campos_obrigatorios = ['mangueira_tipo', 'cliente', 'responsavel_teste', 'data_teste']
        for k in campos_obrigatorios:
            if k in entries and not entries[k].get().strip():
                raise ValueError(f"O campo '{k.replace('_', ' ').capitalize()}' é obrigatório.")

        # Obter opções de geração de documentos
        gerar_cert = entries.get('gerar_cert', tk.BooleanVar(value=True)).get()
        gerar_qr = entries.get('gerar_qr', tk.BooleanVar(value=True)).get()
        gerar_etiqueta = entries.get('gerar_etiqueta', tk.BooleanVar(value=True)).get()
        carta_grafica_path = entries.get('carta_grafica_path', tk.StringVar()).get()

        # Quantidade de registros para criar em lote
        qtd_var = entries.get('qtd_registros_var')
        qtd = int(qtd_var.get()) if qtd_var else 1
        if qtd < 1: qtd = 1
        pts_list = []
        for i in range(qtd):
            pts = salvar_registro(
                entries['mangueira_tipo'].get().strip(),
                entries['terminal_1'].get().strip(),
                entries['terminal_2'].get().strip(),
                comprimento,
                entries['norma'].get().strip(),
                entries['cliente'].get().strip(),
                entries['po'].get().strip(),
                entries['nf'].get().strip(),
                entries['cod_mang_montada'].get().strip(),
                entries['responsavel_teste'].get().strip(),
                entries['data_teste'].get().strip(),
                carta_grafica_path if carta_grafica_path else None,
                gerar_cert, gerar_qr, gerar_etiqueta,
                imprimir_var.get()
            )
            pts_list.append(pts)

        if len(pts_list) == 1:
            messagebox.showinfo("Sucesso",f"Registro criado! PTS: {pts_list[0]}")
        else:
            messagebox.showinfo("Sucesso",f"{len(pts_list)} registros criados! Primeiro PTS: {pts_list[0]}")

        # limpa campos (mantém clientes/mangueiras dropdowns)
        for k,e in entries.items():
            try:
                # spinbox var não limpa
                if k == 'qtd_registros_var': continue
                # checkboxes não limpam
                if k in ['gerar_cert', 'gerar_qr', 'gerar_etiqueta', 'carta_grafica_path']: continue
                e.delete(0,'end')
            except Exception:
                pass

        carregar_treeview()

    except ValueError as ex:
        messagebox.showwarning("Erro de Validação",str(ex))
    except Exception as ex:
        messagebox.showerror("Erro na Criação do Registro",str(ex))


# ---------------- Aba PTS ----------------
tab_pts = tb.Frame(tabControl)
tabControl.add(tab_pts,text="PTS")

# === CONFIGURAÇÃO DO GRID PRINCIPAL DA ABA ===
tab_pts.columnconfigure(0, weight=0)
tab_pts.columnconfigure(1, weight=1)
tab_pts.rowconfigure(0, weight=1)
# ============================================

# 1. PAINEL DE CADASTRO (COLUNA 0) - FIXO
frame_cadastro = tb.LabelFrame(tab_pts,text="✍️ Novo Registro (PTS)",padding=15, bootstyle=PRIMARY)
frame_cadastro.grid(row=0, column=0, sticky="ns", padx=(12, 6), pady=12)

labels = [
    ("Tipo da Mangueira","mangueira_tipo", get_mangueiras()),
    ("Terminal 1","terminal_1", None),
    ("Terminal 2","terminal_2", None),
    ("Comprimento mm","comprimento_mm", None),
    ("Norma","norma", None),
    ("Cliente","cliente", get_clientes()),
    ("PO","po", None),
    ("NF","nf", None),
    ("Cód. Mang Montada","cod_mang_montada", None),
    ("Responsável pelo Teste*","responsavel_teste", None),
    ("Data do Teste*","data_teste", None)
]

for i,(lab,key, values) in enumerate(labels):
    tb.Label(frame_cadastro,text=lab, bootstyle=PRIMARY).grid(row=i,column=0,sticky="w",pady=(8,2))
    if values is not None:
        e = tb.Combobox(frame_cadastro,values=values,width=35)
    else:
        e = tb.Entry(frame_cadastro,width=40)
    e.grid(row=i,column=1,padx=6,pady=(2,8),sticky="w")
    entries[key] = e

# Spinbox para quantidade de registros em lote
tb.Label(frame_cadastro, text="Qtd registros (lote)").grid(row=len(labels), column=0, sticky="w", pady=(6,2))
qtd_var = tb.IntVar(value=1)
sb_qtd = tb.Spinbox(frame_cadastro, from_=1, to=200, textvariable=qtd_var, width=8)
sb_qtd.grid(row=len(labels), column=1, sticky="w", pady=(6,2))
# Guarda a var no dicionário para uso posterior
entries['qtd_registros_var'] = qtd_var

# Campo para Carta Gráfica
tb.Label(frame_cadastro, text="Carta Gráfica").grid(row=len(labels)+1, column=0, sticky="w", pady=(6,2))
carta_grafica_path_var = tk.StringVar()
carta_grafica_entry = tb.Entry(frame_cadastro, textvariable=carta_grafica_path_var, width=30, state='readonly')
carta_grafica_entry.grid(row=len(labels)+1, column=1, sticky="w", pady=(6,2))
entries['carta_grafica_path'] = carta_grafica_path_var

def selecionar_carta_grafica():
    filename = filedialog.askopenfilename(
        title="Selecionar Carta Gráfica",
        filetypes=[("Arquivos suportados", "*.pdf *.jpg *.jpeg *.png *.doc *.docx"), ("Todos os arquivos", "*.*")]
    )
    if filename:
        carta_grafica_path_var.set(filename)

tb.Button(frame_cadastro, text="📁 Selecionar", command=selecionar_carta_grafica, bootstyle=INFO).grid(row=len(labels)+1, column=2, padx=5, pady=(6,2))

# Frame para opções de documentos
documentos_frame = tb.LabelFrame(frame_cadastro, text="📄 Documentos a Gerar", padding=10)
documentos_frame.grid(row=len(labels)+2, column=0, columnspan=3, pady=(15, 5))

# Variáveis para checkboxes
gerar_cert_var = tk.BooleanVar(value=True)
gerar_qr_var = tk.BooleanVar(value=True)
gerar_etiqueta_var = tk.BooleanVar(value=True)

tb.Checkbutton(documentos_frame, text="Gerar Certificado", variable=gerar_cert_var, bootstyle=SUCCESS).pack(side="left", padx=10)
tb.Checkbutton(documentos_frame, text="Gerar QR Code", variable=gerar_qr_var, bootstyle=SUCCESS).pack(side="left", padx=10)
tb.Checkbutton(documentos_frame, text="Gerar Etiqueta", variable=gerar_etiqueta_var, bootstyle=SUCCESS).pack(side="left", padx=10)

# Guardar variáveis no entries
entries['gerar_cert'] = gerar_cert_var
entries['gerar_qr'] = gerar_qr_var
entries['gerar_etiqueta'] = gerar_etiqueta_var

check_frame = tb.Frame(frame_cadastro)
check_frame.grid(row=len(labels)+3, column=0, columnspan=3, pady=(15, 5))
tb.Checkbutton(check_frame,text="Imprimir etiqueta direto",bootstyle="warning",variable=imprimir_var).pack(pady=5)

tb.Button(frame_cadastro,text="🚀 Gerar & Salvar Registro(s)",bootstyle=SUCCESS,
          command=gerar_click).grid(row=len(labels)+4,column=0,columnspan=3,pady=10, sticky="ew")


# 2. PAINEL PRINCIPAL DA TABELA (COLUNA 1) - EXPANSÍVEL
frame_principal_tabela = tb.Frame(tab_pts)
frame_principal_tabela.grid(row=0, column=1, sticky="nsew", padx=(6, 12), pady=12)

frame_principal_tabela.columnconfigure(0, weight=1)
frame_principal_tabela.rowconfigure(1, weight=1)

# A. Painel de Filtros (Linha 0)
frame_filter = tb.LabelFrame(frame_principal_tabela,text="🔎 Filtros de Busca",padding=10)
frame_filter.grid(row=0, column=0, sticky="ew", pady=(0, 10))

filter_keys = [("Cliente","cliente"),("PO","po"),("NF","nf"),("PTS","pts")]
filter_frame_inner = tb.Frame(frame_filter)
filter_frame_inner.pack(fill="x")

for i,(lab,key) in enumerate(filter_keys):
    tb.Label(filter_frame_inner,text=lab).grid(row=0,column=i*2,padx=4)
    e = tb.Entry(filter_frame_inner,width=15)
    e.grid(row=0,column=i*2+1,padx=(4,10))
    filters[key] = e

tb.Button(filter_frame_inner,text="Buscar",bootstyle=INFO,command=carregar_treeview).grid(row=0,column=8,padx=6)
tb.Button(filter_frame_inner,text="Limpar",bootstyle=SECONDARY,command=limpar_filtros).grid(row=0,column=9,padx=6)


# B. Frame da Treeview (Linha 1)
frame_tree = tb.Frame(frame_principal_tabela)
frame_tree.grid(row=1, column=0, sticky="nsew", pady=(0, 4))

cols_pts = ("ID","Data","Mangueira","Terminal 1","Terminal 2","Comprimento mm","Norma","Cliente","PO","NF","PTS","Cód Mang Montada","Responsável Teste","Data Teste")
tree_pts = tb.Treeview(frame_tree,columns=cols_pts,show="headings",bootstyle="info-table", selectmode="extended")

for col in cols_pts:
    tree_pts.heading(col,text=col)
    if col == "ID":
        tree_pts.column(col,anchor="center",width=40, stretch=False)
    elif col in ("Data"):
        tree_pts.column(col,anchor="w",width=130)
    elif col in ("Comprimento mm", "NF", "PO"):
        tree_pts.column(col,anchor="center",width=90)
    elif col in ("PTS"):
        tree_pts.column(col,anchor="w",width=150)
    else:
        tree_pts.column(col,anchor="w",width=150)

tree_pts.pack(fill="both",expand=True,side="left")

sb_pts = tb.Scrollbar(frame_tree,orient="vertical",command=tree_pts.yview)
sb_pts.pack(side="right",fill="y")
tree_pts.configure(yscrollcommand=sb_pts.set)

tree_pts.bind("<Double-1>", lambda event: editar_item(tree_pts, "registros", event))

# C. Botões de Ação da Tabela (Linha 2)
btn_frame_pts = tb.Frame(frame_principal_tabela)
btn_frame_pts.grid(row=2, column=0, pady=4, sticky="ew")

tb.Button(btn_frame_pts, text="Editar PTS (Selecionado)", bootstyle=PRIMARY, command=lambda: editar_item(tree_pts,"registros")).pack(side="left", padx=6)
tb.Button(btn_frame_pts, text="🔁 Atualizar Lista", bootstyle=SECONDARY, command=carregar_treeview).pack(side="left", padx=6)
tb.Button(btn_frame_pts, text="📥 Exportar Excel (Banco Todo)", bootstyle=INFO, command=lambda: exportar_tabela_excel("registros")).pack(side="left", padx=6)
tb.Button(btn_frame_pts, text="📤 Exportar Selecionados", bootstyle=INFO, command=lambda: exportar_selecionados_excel(tree_pts,"registros")).pack(side="left", padx=6)

# ---------------- Clientes ----------------
tab_clientes = tb.Frame(tabControl)
tabControl.add(tab_clientes,text="Clientes")

frame_cli = tb.LabelFrame(tab_clientes,text="Cadastrar Cliente",padding=10)
frame_cli.pack(fill="x", padx=12, pady=6)

tb.Label(frame_cli,text="Nome curto").grid(row=0,column=0,padx=4,pady=4)
nome_curto_entry = tb.Entry(frame_cli,width=40); nome_curto_entry.grid(row=0,column=1,padx=4,pady=4)

tb.Label(frame_cli,text="Razão Social").grid(row=1,column=0,padx=4,pady=4)
razao_entry = tb.Entry(frame_cli,width=60); razao_entry.grid(row=1,column=1,padx=4,pady=4)

tb.Button(frame_cli,text="Salvar Cliente",bootstyle=SUCCESS,
            command=lambda: salvar_cliente(nome_curto_entry.get().strip(),razao_entry.get().strip(),carregar_treeview_clientes)).grid(row=2,column=0,columnspan=2,pady=6)

frame_tree_cli = tb.Frame(tab_clientes)
frame_tree_cli.pack(fill="both",expand=True,padx=12,pady=(6,2))

cols_cli = ("ID","Nome Curto","Razão Social")
tree_clientes = tb.Treeview(frame_tree_cli,columns=cols_cli,show="headings",bootstyle="info-table", selectmode="extended")
for col in cols_cli:
    tree_clientes.heading(col,text=col)
    tree_clientes.column(col,anchor="w",width=150)

tree_clientes.pack(fill="both",expand=True,side="left")

sb_cli = tb.Scrollbar(frame_tree_cli,orient="vertical",command=tree_clientes.yview)
sb_cli.pack(side="right",fill="y")
tree_clientes.configure(yscrollcommand=sb_cli.set)

tree_clientes.bind("<Double-1>", lambda event: editar_item(tree_clientes, "clientes", event))

btn_frame_cli = tb.Frame(tab_clientes)
btn_frame_cli.pack(pady=4)

tb.Button(btn_frame_cli,text="Editar Cliente (Selecionado)", bootstyle=PRIMARY,command=lambda: editar_item(tree_clientes,"clientes")).pack(side="left",padx=6)
tb.Button(btn_frame_cli, text="🔁 Atualizar", bootstyle=SECONDARY, command=carregar_treeview_clientes).pack(side="left", padx=6)
tb.Button(btn_frame_cli, text="📥 Exportar Excel (Banco Todo)", bootstyle=INFO, command=lambda: exportar_tabela_excel("clientes")).pack(side="left", padx=6)
tb.Button(btn_frame_cli, text="📤 Exportar Selecionados", bootstyle=INFO, command=lambda: exportar_selecionados_excel(tree_clientes,"clientes")).pack(side="left", padx=6)

# ---------------- Mangueiras ----------------
tab_mang = tb.Frame(tabControl)
tabControl.add(tab_mang,text="Mangueiras")

frame_mang = tb.LabelFrame(tab_mang,text="Cadastrar Mangueira",padding=10)
frame_mang.pack(fill="x", padx=12, pady=6)

campos_mang = ["Código","Max Pressão Trabalho","Min Pressão Ruptura","Diâmetro","Min Raio Curvatura","Gama Temperatura","Peso/Metro","Pressão Teste"]
entries_mang = {}

for i,c in enumerate(campos_mang):
    tb.Label(frame_mang,text=c).grid(row=i,column=0,padx=6,pady=4,sticky="w")
    e = tb.Entry(frame_mang,width=50)
    e.grid(row=i,column=1,padx=6,pady=4,sticky="w")
    entries_mang[c] = e

tb.Button(frame_mang,text="Salvar Mangueira",bootstyle=SUCCESS,
            command=lambda: salvar_mangueira([entries_mang[c].get() for c in campos_mang],carregar_treeview_mangueiras)).grid(row=len(campos_mang),column=0,columnspan=2,pady=6)

frame_tree_mang = tb.Frame(tab_mang)
frame_tree_mang.pack(fill="both",expand=True,padx=12,pady=(6,2))

cols_mang = ("ID",)+tuple(campos_mang)
tree_mang = tb.Treeview(frame_tree_mang,columns=cols_mang,show="headings",bootstyle="info-table", selectmode="extended")
for col in cols_mang:
    tree_mang.heading(col,text=col)
    tree_mang.column(col,anchor="w",width=120)

tree_mang.pack(fill="both",expand=True,side="left")

sb_mang = tb.Scrollbar(frame_tree_mang,orient="vertical",command=tree_mang.yview)
sb_mang.pack(side="right",fill="y")
tree_mang.configure(yscrollcommand=sb_mang.set)

tree_mang.bind("<Double-1>", lambda event: editar_item(tree_mang, "mangueiras", event))

btn_frame_mang = tb.Frame(tab_mang)
btn_frame_mang.pack(pady=4)

tb.Button(btn_frame_mang,text="Editar Mangueira (Selecionado)", bootstyle=PRIMARY,command=lambda: editar_item(tree_mang,"mangueiras")).pack(side="left",padx=6)
tb.Button(btn_frame_mang, text="🔁 Atualizar", bootstyle=SECONDARY, command=carregar_treeview_mangueiras).pack(side="left", padx=6)
tb.Button(btn_frame_mang, text="📥 Exportar Excel (Banco Todo)", bootstyle=INFO, command=lambda: exportar_tabela_excel("mangueiras")).pack(side="left", padx=6)
tb.Button(btn_frame_mang, text="📤 Exportar Selecionados", bootstyle=INFO, command=lambda: exportar_selecionados_excel(tree_mang,"mangueiras")).pack(side="left", padx=6)

# ---------------- Certificados ----------------
tab_cert = tb.Frame(tabControl)
tabControl.add(tab_cert,text="Certificados")

frame_cert = tb.LabelFrame(tab_cert,text="Abrir Certificado",padding=10)
frame_cert.pack(fill="x", padx=12, pady=6)

tb.Label(frame_cert,text="Selecione PTS:").grid(row=0,column=0,padx=4,pady=4)
pts_cert_combo = tb.Combobox(frame_cert,values=[],width=40); pts_cert_combo.grid(row=0,column=1,padx=4,pady=4)

tb.Button(frame_cert,text="Abrir Word",bootstyle=PRIMARY,
            command=lambda: abrir_certificado(pts_cert_combo.get().strip(),"word")).grid(row=0,column=2,padx=6)

tb.Button(frame_cert,text="Abrir PDF",bootstyle=PRIMARY,
            command=lambda: abrir_certificado(pts_cert_combo.get().strip(),"pdf")).grid(row=0,column=3,padx=6)

# ---------------- QR/Etiquetas ----------------
tab_qr = tb.Frame(tabControl)
tabControl.add(tab_qr,text="QR / Etiquetas")

frame_qr = tb.LabelFrame(tab_qr,text="Visualizar QR/Etiqueta",padding=10)
frame_qr.pack(fill="x", padx=12, pady=6)

tb.Label(frame_qr,text="Selecione PTS:").grid(row=0,column=0,padx=4,pady=4)
pts_qr_combo = tb.Combobox(frame_qr,values=[],width=40); pts_qr_combo.grid(row=0,column=1,padx=4,pady=4)

tb.Button(frame_qr,text="Abrir QR Code",bootstyle=PRIMARY,command=lambda: abrir_qr(pts_qr_combo.get().strip())).grid(row=0,column=2,padx=6)
tb.Button(frame_qr,text="Abrir Etiqueta PDF",bootstyle=PRIMARY,command=lambda: abrir_etiqueta(pts_qr_combo.get().strip())).grid(row=0,column=3,padx=6)

# ---------------- Inicializar dados ----------------
carregar_treeview()
carregar_treeview_clientes()
carregar_treeview_mangueiras()
atualizar_pts_comboboxes()

# Expor funções locais para o escopo global, para que a função global editar_item possa chamá-las
globals()['carregar_treeview'] = carregar_treeview
globals()['carregar_treeview_clientes'] = carregar_treeview_clientes
globals()['carregar_treeview_mangueiras'] = carregar_treeview_mangueiras
globals()['atualizar_pts_comboboxes'] = atualizar_pts_comboboxes
globals()['excluir_item'] = excluir_item
globals()['abrir_pop_impressao'] = abrir_pop_impressao
globals()['atualizar_dropdowns'] = atualizar_dropdowns

return root
```

# ---------------- Main ----------------

if __name__ == "__main__":
app = montar\_interface()
app.mainloop()
