# sistema_mangueiras_completo.py

# Imports do sistema
import os
import sys
import sqlite3
import random
import string
import subprocess
from datetime import datetime

# Imports para interface grafica
import tkinter as tk
from tkinter import messagebox, filedialog
import ttkbootstrap as tb
from ttkbootstrap.constants import *

# Imports para manipulação de dados
import pandas as pd

# Imports para dashboard e graficos
try:
    import matplotlib.pyplot as plt
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    matplotlib_available = True
except ImportError:
    matplotlib_available = False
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
DB_FILE = "mangueiras.db"
QR_DIR = "qrcodes"
ETIQUETA_DIR = "etiquetas"
CERT_DIR = "certificados"
WORD_TEMPLATE = "modelo_certificado.docx"  # modelo com placeholders
SUMATRA_PATH = r"C:\Program Files\SumatraPDF\SumatraPDF.exe"
PRINTER_NAME = "ByLabel"

os.makedirs(QR_DIR, exist_ok=True)
os.makedirs(ETIQUETA_DIR, exist_ok=True)
os.makedirs(CERT_DIR, exist_ok=True)

# global root placeholder (será definido em montar_interface)
root = None

# ---------------- Database ----------------
def get_conn():
    return sqlite3.connect(DB_FILE)

def criar_ou_atualizar_banco():
    conn = get_conn()
    cur = conn.cursor()
    # Tabela registros
    cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='registros'")
    if cur.fetchone() is None:
        cur.execute("""
            CREATE TABLE registros (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                data_iso TEXT,
                mangueira_tipo TEXT,
                terminal_1 TEXT,
                terminal_2 TEXT,
                comprimento_mm INTEGER,
                norma TEXT,
                cliente TEXT,
                po TEXT,
                nf TEXT,
                pts TEXT UNIQUE,
                cod_mang_montada TEXT
            )
        """)
    # Tabela clientes
    cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='clientes'")
    if cur.fetchone() is None:
        cur.execute("""
            CREATE TABLE clientes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nome_curto TEXT UNIQUE,
                razao_social TEXT
            )
        """)
    # Tabela mangueiras
    cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='mangueiras'")
    if cur.fetchone() is None:
        cur.execute("""
            CREATE TABLE mangueiras (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT UNIQUE,
                max_pressao_trabalho TEXT,
                min_pressao_ruptura TEXT,
                diametro TEXT,
                min_raio_curvatura TEXT,
                gama_temperatura TEXT,
                peso_metro TEXT,
                pressao_teste TEXT
            )
        """)
    conn.commit()
    conn.close()

# ---------------- Helpers ----------------
def get_clientes():
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("SELECT nome_curto FROM clientes ORDER BY nome_curto ASC")
    rows = [r[0] for r in cur.fetchall()]
    conn.close()
    return rows

def get_mangueiras():
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("SELECT codigo FROM mangueiras ORDER BY codigo ASC")
    rows = [r[0] for r in cur.fetchall()]
    conn.close()
    return rows

def atualizar_dropdowns(entries):
    if 'cliente' in entries: entries['cliente']['values'] = get_clientes()
    if 'mangueira_tipo' in entries: entries['mangueira_tipo']['values'] = get_mangueiras()

def gerar_pts_aleatorio(tamanho=8, prefixo="HP-"):
    conn = get_conn()
    cur = conn.cursor()
    while True:
        sufixo = ''.join(random.choices(string.ascii_uppercase + string.digits, k=tamanho))
        codigo = f"{prefixo}{sufixo}"
        cur.execute("SELECT 1 FROM registros WHERE pts = ?", (codigo,))
        if cur.fetchone() is None:
            conn.close()
            return codigo

def gerar_qrcode(pts_code):
    filepath = os.path.join(QR_DIR, f"{pts_code}.png")
    img = qrcode.make(pts_code)
    img.save(filepath)
    return filepath

# ---------------- Word Certificate with formatting ----------------
# Map placeholders to formatting: (font_name, size_pt, bold)
PLACEHOLDER_FORMAT = {
    "{CLIENTE}": ("Arial", 10, True),
    "{PO}": ("Arial", 10, True),
    "{PTS}": ("Arial", 10, True),
    "{MANGUEIRA}": ("Arial", 10, False),
    "{COD_MANG_MONTADA}": ("Arial", 10, True),
    "{NF}": ("Arial", 10, True),
    "{NORMA}": ("Arial", 10, False),
    "{TERMINAL_1}": ("Times New Roman", 10, False),
    "{TERMINAL_2}": ("Times New Roman", 10, False),
    "{COMPRIMENTO_MM}": ("Arial", 10, False)  # fallback
}

def aplicar_formatacao_run(run, placeholder):
    fmt = PLACEHOLDER_FORMAT.get(placeholder, ("Arial",10,False))
    nome, tamanho, negrito = fmt
    font = run.font
    font.name = nome
    font.size = Pt(tamanho)
    font.bold = bool(negrito)
    # For Word to truly change font name sometimes requires setting run._element.rPr.rFonts - but run.font.name is usually enough.

def substituir_e_formatar_doc(doc, placeholders):
    """
    Substitui placeholders por valores e aplica formatação nos runs onde foi substituído.
    placeholders: dict {placeholder: value}
    """
    # Paragraphs
    for para in doc.paragraphs:
        for run in list(para.runs):
            text = run.text
            for ph, val in placeholders.items():
                if ph in text:
                    # substitui todas ocorrências do placeholder no run
                    new_text = text.replace(ph, str(val))
                    run.text = new_text
                    aplicar_formatacao_run(run, ph)
                    # update local text var if multiple placeholders in same run
                    text = run.text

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

def gerar_certificado_word_pdf(reg):
    """
    Gera DOCX e tenta converter para PDF. Aplica formatação conforme PLACEHOLDER_FORMAT.
    reg: dict com chaves: pts, data_iso, mangueira_tipo, terminal_1, terminal_2,
         comprimento_mm, norma, cliente, po, nf, cod_mang_montada
    """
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

    word_path = os.path.join(CERT_DIR, f"{reg.get('pts','')}_certificado.docx")
    doc.save(word_path)

    pdf_path = os.path.join(CERT_DIR, f"{reg.get('pts','')}_certificado.pdf")
    try:
        if convert is not None:
            convert(word_path, pdf_path)
        else:
            messagebox.showwarning("Aviso de Conversão", "Módulo docx2pdf não está disponível. Instale com: pip install docx2pdf")
            pdf_path = None
    except Exception as e:
        messagebox.showwarning("Aviso de Conversão", f"Não foi possível converter DOCX para PDF (Word instalado?). Erro: {e}")
        pdf_path = None

    return word_path, pdf_path

# ---------------- Etiqueta PDF ----------------
def gerar_etiqueta_pdf(reg):
    pts = reg['pts']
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

# ---------------- Impressão Sumatra (múltiplas cópias suportadas) ----------------
def imprimir_pdf_sumatra(pdf_path, printer_name=PRINTER_NAME, copies=1):
    if not os.path.exists(SUMATRA_PATH):
        raise FileNotFoundError(f"SumatraPDF não encontrado no caminho configurado: {SUMATRA_PATH}")
    # Simples e robusto: executa a impressão tantas vezes quanto 'copies'.
    for i in range(max(1, int(copies))):
        subprocess.run([SUMATRA_PATH, "-print-to", printer_name, "-silent", pdf_path], check=False)

# ---------------- DB operations ----------------
def salvar_registro(mangueira_tipo, terminal_1, terminal_2, comprimento_mm, norma, cliente, po, nf, cod_mang_montada='', imprimir=False):
    try:
        comprimento_mm = int(comprimento_mm)
    except ValueError:
        raise ValueError("Comprimento deve ser um número inteiro.")

    pts = gerar_pts_aleatorio()
    data_iso = datetime.now().isoformat(sep=' ', timespec='seconds')
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("""INSERT INTO registros 
        (data_iso,mangueira_tipo,terminal_1,terminal_2,comprimento_mm,norma,cliente,po,nf,pts,cod_mang_montada)
        VALUES (?,?,?,?,?,?,?,?,?,?,?)""",(data_iso,mangueira_tipo,terminal_1,terminal_2,comprimento_mm,norma,cliente,po,nf,pts,cod_mang_montada))
    conn.commit()
    conn.close()

    reg = {'pts': pts,'mangueira_tipo': mangueira_tipo,'terminal_1': terminal_1,'terminal_2': terminal_2,
           'comprimento_mm': comprimento_mm,'norma': norma,'cliente': cliente,'po': po,'nf': nf,
           'cod_mang_montada': cod_mang_montada,'data_iso': data_iso}

    gerar_qrcode(pts)
    etiqueta_pdf_path = gerar_etiqueta_pdf(reg)
    gerar_certificado_word_pdf(reg)

    if imprimir:
        try:
            imprimir_pdf_sumatra(etiqueta_pdf_path)
        except Exception as e:
            messagebox.showwarning("Aviso de Impressão", f"Falha na impressão da etiqueta (SumatraPDF/Impressora): {e}")

    return pts

def salvar_cliente(nome_curto, razao_social, atualizar_tree_clientes):
    if not nome_curto or not razao_social: return
    conn = get_conn()
    cur = conn.cursor()
    try:
        cur.execute("INSERT INTO clientes(nome_curto,razao_social) VALUES (?,?)",(nome_curto,razao_social))
        conn.commit()
        messagebox.showinfo("Sucesso","Cliente salvo!")
        atualizar_tree_clientes()
    except sqlite3.IntegrityError:
        messagebox.showwarning("Aviso","Nome curto já existe!")
    conn.close()

def salvar_mangueira(dados, atualizar_tree_mangueiras):
    if not dados[0]: return
    conn = get_conn()
    cur = conn.cursor()
    try:
        cur.execute("""INSERT INTO mangueiras(codigo,max_pressao_trabalho,min_pressao_ruptura,diametro,min_raio_curvatura,gama_temperatura,peso_metro,pressao_teste)
                     VALUES (?,?,?,?,?,?,?,?)""",dados)
        conn.commit()
        messagebox.showinfo("Sucesso","Mangueira salva!")
        atualizar_tree_mangueiras()
    except sqlite3.IntegrityError:
        messagebox.showwarning("Aviso","Código já existe!")
    conn.close()

def exportar_tabela_excel(tabela):
    conn = get_conn()
    df = pd.read_sql(f"SELECT * FROM {tabela}", conn)
    conn.close()
    if df.empty:
        messagebox.showwarning("Aviso", "Tabela vazia!")
        return
    path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files","*.xlsx")])
    if path:
        df.to_excel(path, index=False)
        messagebox.showinfo("Sucesso", f"Tabela {tabela} exportada!")

def exportar_selecionados_excel(tree, tabela):
    sel = tree.selection()
    if not sel:
        messagebox.showwarning("Aviso","Nenhum item selecionado!")
        return
    conn = get_conn()
    ids = [tree.item(s)['values'][0] for s in sel]
    df = pd.read_sql(f"SELECT * FROM {tabela} WHERE id IN ({','.join(['?']*len(ids))})", conn, params=ids)
    conn.close()
    if df.empty: return
    path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files","*.xlsx")])
    if path:
        df.to_excel(path, index=False)
        messagebox.showinfo("Sucesso","Itens selecionados exportados!")

# ---------------- Função global de edição (solicitada) ----------------
def editar_item(tree, tabela, event=None):
    global root
    sel = tree.selection()
    if not sel:
        # Permite que o botão de editar funcione se selecionou a linha, mas o duplo clique ignora.
        if event:
            return
        messagebox.showwarning("Aviso", "Selecione um item para editar.")
        return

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
                except Exception as ex2:
                    print(f"Erro ao recarregar treeview: {ex2}")

                pop.destroy()
            except Exception as ex:
                messagebox.showerror("Erro", f"Erro ao salvar: {ex}")
            finally:
                conn.close()

        tb.Button(pop, text="Salvar", bootstyle=SUCCESS, command=salvar_pop).grid(row=row_num, column=0, columnspan=2, pady=10)

    elif tabela == "clientes":
        # Campos para clientes
        campos_edicao = {
            "Nome Curto": ('nome_curto', None),
            "Razão Social": ('razao_social', None)
        }

        row_num = 0
        for label_text, (key_db, values) in campos_edicao.items():
            tb.Label(pop, text=label_text).grid(row=row_num, column=0, padx=6, pady=4, sticky="w")
            e = tb.Entry(pop, width=40)
            e.insert(0, str(reg_data.get(key_db, '')))
            e.grid(row=row_num, column=1, padx=6, pady=4)
            entries_pop[key_db] = e
            row_num += 1

        def salvar_pop():
            conn = get_conn()
            cur = conn.cursor()
            try:
                cur.execute("UPDATE clientes SET nome_curto=?, razao_social=? WHERE id=?",
                            (entries_pop["nome_curto"].get(), entries_pop["razao_social"].get(), item_id))
                conn.commit()
                messagebox.showinfo("Sucesso", "Cliente atualizado!")
                try:
                    carregar_treeview_clientes()
                except Exception as ex2:
                    print(f"Erro ao recarregar treeview clientes: {ex2}")
                pop.destroy()
            except sqlite3.IntegrityError:
                messagebox.showwarning("Aviso", "Nome curto já existe!")
            finally:
                conn.close()

        tb.Button(pop, text="Salvar", bootstyle=SUCCESS, command=salvar_pop).grid(row=row_num, column=0, columnspan=2, pady=10)

    elif tabela == "mangueiras":
        # Campos para mangueiras
        campos_edicao = {
            "Código": ('codigo', None),
            "Max Pressão Trabalho": ('max_pressao_trabalho', None),
            "Min Pressão Ruptura": ('min_pressao_ruptura', None),
            "Diâmetro": ('diametro', None),
            "Min Raio Curvatura": ('min_raio_curvatura', None),
            "Gama Temperatura": ('gama_temperatura', None),
            "Peso por Metro": ('peso_metro', None),
            "Pressão Teste": ('pressao_teste', None)
        }

        row_num = 0
        for label_text, (key_db, values) in campos_edicao.items():
            tb.Label(pop, text=label_text).grid(row=row_num, column=0, padx=6, pady=4, sticky="w")
            e = tb.Entry(pop, width=40)
            e.insert(0, str(reg_data.get(key_db, '')))
            e.grid(row=row_num, column=1, padx=6, pady=4)
            entries_pop[key_db] = e
            row_num += 1

        def salvar_pop():
            conn = get_conn()
            cur = conn.cursor()
            try:
                cur.execute("""UPDATE mangueiras SET 
                                codigo=?, max_pressao_trabalho=?, min_pressao_ruptura=?, 
                                diametro=?, min_raio_curvatura=?, gama_temperatura=?, 
                                peso_metro=?, pressao_teste=? 
                            WHERE id=?""",
                            (entries_pop["codigo"].get(),
                             entries_pop["max_pressao_trabalho"].get(),
                             entries_pop["min_pressao_ruptura"].get(),
                             entries_pop["diametro"].get(),
                             entries_pop["min_raio_curvatura"].get(),
                             entries_pop["gama_temperatura"].get(),
                             entries_pop["peso_metro"].get(),
                             entries_pop["pressao_teste"].get(),
                             item_id))
                conn.commit()
                messagebox.showinfo("Sucesso", "Mangueira atualizada!")
                try:
                    carregar_treeview_mangueiras()
                except Exception as ex2:
                    print(f"Erro ao recarregar treeview mangueiras: {ex2}")
                pop.destroy()
            except sqlite3.IntegrityError:
                messagebox.showwarning("Aviso", "Código já existe!")
            finally:
                conn.close()

        tb.Button(pop, text="Salvar", bootstyle=SUCCESS, command=salvar_pop).grid(row=row_num, column=0, columnspan=2, pady=10)

def excluir_item(tree, tabela):
    sel = tree.selection()
    if not sel:
        messagebox.showwarning("Aviso","Selecione um item para excluir!")
        return
    if not messagebox.askyesno("Confirmação", "Tem certeza que deseja excluir o(s) item(s) selecionado(s)?"):
        return
    conn = get_conn()
    cur = conn.cursor()
    ids = [tree.item(s)['values'][0] for s in sel]
    cur.execute(f"DELETE FROM {tabela} WHERE id IN ({','.join(['?']*len(ids))})", ids)
    conn.commit()
    conn.close()
    messagebox.showinfo("Sucesso","Item(ns) excluído(s)!")
    # Recarrega a treeview correspondente
    if tabela == "registros":
        carregar_treeview()
    elif tabela == "clientes":
        carregar_treeview_clientes()
    elif tabela == "mangueiras":
        carregar_treeview_mangueiras()

# ---------------- Interface Gráfica Principal ----------------
def montar_interface():
    global root
    criar_ou_atualizar_banco()

    # root = tb.Window(title="Sistema de Mangueiras - HP Hoses", themename="flatly", size=(1200,700))
    root = tk.Tk()
    root.title("Sistema de Mangueiras - HP Hoses")
    root.geometry("1200x700")

    nb = tb.Notebook(root, bootstyle="primary")
    nb.pack(fill=BOTH, expand=YES, padx=10, pady=10)

    # Aba: Cadastro de Mangueiras
    frm_cad = tb.Frame(nb)
    nb.add(frm_cad, text="Cadastro de Mangueiras")

    # Campos do cadastro
    campos = ["mangueira_tipo", "terminal_1", "terminal_2", "comprimento_mm", "norma", "cliente", "po", "nf", "cod_mang_montada"]
    labels = ["Mangueira", "Terminal 1", "Terminal 2", "Comprimento (mm)", "Norma", "Cliente", "PO", "NF", "Cód Mang Montada"]
    entries = {}

    def criar_labeled_entry(parent, label, row, campos_list=None):
        tb.Label(parent, text=label).grid(row=row, column=0, padx=6, pady=4, sticky="w")
        if campos_list:
            cb = tb.Combobox(parent, width=40)
            cb.grid(row=row, column=1, padx=6, pady=4)
            return cb
        else:
            e = tb.Entry(parent, width=40)
            e.grid(row=row, column=1, padx=6, pady=4)
            return e

    for i, (campo, label) in enumerate(zip(campos, labels)):
        if campo in ["mangueira_tipo", "cliente"]:
            entries[campo] = criar_labeled_entry(frm_cad, label, i, True)
        else:
            entries[campo] = criar_labeled_entry(frm_cad, label, i)

    # Botões
    def on_salvar():
        try:
            salvar_registro(
                entries["mangueira_tipo"].get(),
                entries["terminal_1"].get(),
                entries["terminal_2"].get(),
                entries["comprimento_mm"].get(),
                entries["norma"].get(),
                entries["cliente"].get(),
                entries["po"].get(),
                entries["nf"].get(),
                entries["cod_mang_montada"].get(),
                imprimir=False
            )
            messagebox.showinfo("Sucesso", "Registro salvo com sucesso!")
            limpar_campos()
            carregar_treeview()
        except Exception as e:
            messagebox.showerror("Erro", str(e))

    def on_salvar_imprimir():
        try:
            pts = salvar_registro(
                entries["mangueira_tipo"].get(),
                entries["terminal_1"].get(),
                entries["terminal_2"].get(),
                entries["comprimento_mm"].get(),
                entries["norma"].get(),
                entries["cliente"].get(),
                entries["po"].get(),
                entries["nf"].get(),
                entries["cod_mang_montada"].get(),
                imprimir=True
            )
            messagebox.showinfo("Sucesso", f"Registro salvo com sucesso! PTS: {pts}")
            limpar_campos()
            carregar_treeview()
        except Exception as e:
            messagebox.showerror("Erro", str(e))

    def limpar_campos():
        for e in entries.values():
            e.delete(0, END)

    tb.Button(frm_cad, text="Salvar", bootstyle=SUCCESS, command=on_salvar).grid(row=len(campos), column=0, padx=6, pady=8)
    tb.Button(frm_cad, text="Salvar + Imprimir", bootstyle=PRIMARY, command=on_salvar_imprimir).grid(row=len(campos), column=1, padx=6, pady=8)
    tb.Button(frm_cad, text="Limpar", bootstyle=SECONDARY, command=limpar_campos).grid(row=len(campos), column=2, padx=6, pady=8)

    # Treeview para listar registros
    tree = tb.Treeview(frm_cad, columns=("id", "data", "mangueira", "terminal_1", "terminal_2", "comprimento", "norma", "cliente", "po", "nf", "pts", "cod_montada"), show="headings", bootstyle="primary")
    for col, text in zip(tree["columns"], ["ID", "Data", "Mangueira", "Terminal 1", "Terminal 2", "Comprimento", "Norma", "Cliente", "PO", "NF", "PTS", "Cód Montada"]):
        tree.heading(col, text=text)
        tree.column(col, width=80)
    tree.grid(row=len(campos)+1, column=0, columnspan=4, padx=6, pady=6, sticky="nsew")

    # Scrollbars
    vsb = tb.Scrollbar(frm_cad, orient="vertical", command=tree.yview)
    vsb.grid(row=len(campos)+1, column=4, sticky="ns")
    tree.configure(yscrollcommand=vsb.set)

    # Bind duplo clique para editar
    tree.bind("<Double-1>", lambda e: editar_item(tree, "registros", e))

    # Frame para botões de exportação
    frm_export = tb.Frame(frm_cad)
    frm_export.grid(row=len(campos)+2, column=0, columnspan=4, pady=6)
    tb.Button(frm_export, text="Exportar Todos Excel", bootstyle=INFO, command=lambda: exportar_tabela_excel("registros")).pack(side="left", padx=6)
    tb.Button(frm_export, text="Exportar Selecionados Excel", bootstyle=INFO, command=lambda: exportar_selecionados_excel(tree, "registros")).pack(side="left", padx=6)
    tb.Button(frm_export, text="Editar", bootstyle=WARNING, command=lambda: editar_item(tree, "registros")).pack(side="left", padx=6)
    tb.Button(frm_export, text="Excluir", bootstyle=DANGER, command=lambda: excluir_item(tree, "registros")).pack(side="left", padx=6)

    # Aba: Clientes
    frm_clientes = tb.Frame(nb)
    nb.add(frm_clientes, text="Clientes")

    tb.Label(frm_clientes, text="Nome Curto").grid(row=0, column=0, padx=6, pady=4, sticky="w")
    e_cliente_nome = tb.Entry(frm_clientes, width=40)
    e_cliente_nome.grid(row=0, column=1, padx=6, pady=4)

    tb.Label(frm_clientes, text="Razão Social").grid(row=1, column=0, padx=6, pady=4, sticky="w")
    e_cliente_razao = tb.Entry(frm_clientes, width=40)
    e_cliente_razao.grid(row=1, column=1, padx=6, pady=4)

    def salvar_cliente_interface():
        salvar_cliente(e_cliente_nome.get(), e_cliente_razao.get(), carregar_treeview_clientes)
        e_cliente_nome.delete(0, END)
        e_cliente_razao.delete(0, END)

    tb.Button(frm_clientes, text="Salvar Cliente", bootstyle=SUCCESS, command=salvar_cliente_interface).grid(row=2, column=0, columnspan=2, pady=8)

    # Treeview clientes
    tree_clientes = tb.Treeview(frm_clientes, columns=("id", "nome_curto", "razao_social"), show="headings", bootstyle="primary")
    for col, text in zip(tree_clientes["columns"], ["ID", "Nome Curto", "Razão Social"]):
        tree_clientes.heading(col, text=text)
        tree_clientes.column(col, width=200)
    tree_clientes.grid(row=3, column=0, columnspan=2, padx=6, pady=6, sticky="nsew")

    tree_clientes.bind("<Double-1>", lambda e: editar_item(tree_clientes, "clientes", e))

    frm_export_clientes = tb.Frame(frm_clientes)
    frm_export_clientes.grid(row=4, column=0, columnspan=2, pady=6)
    tb.Button(frm_export_clientes, text="Exportar Excel", bootstyle=INFO, command=lambda: exportar_tabela_excel("clientes")).pack(side="left", padx=6)
    tb.Button(frm_export_clientes, text="Editar", bootstyle=WARNING, command=lambda: editar_item(tree_clientes, "clientes")).pack(side="left", padx=6)
    tb.Button(frm_export_clientes, text="Excluir", bootstyle=DANGER, command=lambda: excluir_item(tree_clientes, "clientes")).pack(side="left", padx=6)

    # Aba: Mangueiras
    frm_mangueiras = tb.Frame(nb)
    nb.add(frm_mangueiras, text="Mangueiras")

    campos_mang = ["codigo", "max_pressao_trabalho", "min_pressao_ruptura", "diametro", "min_raio_curvatura", "gama_temperatura", "peso_metro", "pressao_teste"]
    labels_mang = ["Código", "Max Pressão Trabalho", "Min Pressão Ruptura", "Diâmetro", "Min Raio Curvatura", "Gama Temperatura", "Peso por Metro", "Pressão Teste"]
    entries_mang = {}

    for i, (campo, label) in enumerate(zip(campos_mang, labels_mang)):
        tb.Label(frm_mangueiras, text=label).grid(row=i, column=0, padx=6, pady=4, sticky="w")
        entries_mang[campo] = tb.Entry(frm_mangueiras, width=40)
        entries_mang[campo].grid(row=i, column=1, padx=6, pady=4)

    def salvar_mangueira_interface():
        dados = [entries_mang[campo].get() for campo in campos_mang]
        salvar_mangueira(dados, carregar_treeview_mangueiras)
        for e in entries_mang.values():
            e.delete(0, END)

    tb.Button(frm_mangueiras, text="Salvar Mangueira", bootstyle=SUCCESS, command=salvar_mangueira_interface).grid(row=len(campos_mang), column=0, columnspan=2, pady=8)

    # Treeview mangueiras
    tree_mang = tb.Treeview(frm_mangueiras, columns=tuple(["id"] + campos_mang), show="headings", bootstyle="primary")
    for col, text in zip(tree_mang["columns"], ["ID"] + labels_mang):
        tree_mang.heading(col, text=text)
        tree_mang.column(col, width=120)
    tree_mang.grid(row=len(campos_mang)+1, column=0, columnspan=2, padx=6, pady=6, sticky="nsew")

    tree_mang.bind("<Double-1>", lambda e: editar_item(tree_mang, "mangueiras", e))

    def abrir_carta_grafica_mangueira_selecionada():
        sel = tree_mang.selection()
        if not sel:
            messagebox.showwarning("Abrir Carta Gráfica", "Selecione uma mangueira na lista.")
            return
        try:
            vals = tree_mang.item(sel[0])["values"]
            item_id = vals[0]
            codigo = vals[1] if len(vals) > 1 else None
        except Exception:
            messagebox.showerror("Abrir Carta Gráfica", "Falha ao obter a seleção.")
            return

        path = None
        try:
            conn = get_conn(); cur = conn.cursor()
            try:
                cur.execute("SELECT carta_grafica_path FROM mangueiras WHERE id=?", (item_id,))
                row = cur.fetchone()
                path = row[0] if row else None
            except Exception:
                # Coluna pode não existir nesta versão do módulo
                path = None
            conn.close()
        except Exception:
            path = None

        try:
            import os, glob, webbrowser
            base_dir = os.path.join(os.getcwd(), "mangueiras_docs")
            if not path:
                # Tentar localizar por código em subpastas
                if codigo:
                    codigo_dir = os.path.join(base_dir, str(codigo))
                    if os.path.isdir(codigo_dir):
                        # Preferir arquivos que contenham 'carta' no nome
                        matches = glob.glob(os.path.join(codigo_dir, "**", "*carta*"), recursive=True)
                        if not matches:
                            matches = glob.glob(os.path.join(codigo_dir, "**", "*"), recursive=True)
                        if matches:
                            path = matches[0]
                # Fallback: procurar por base name padrão em toda a árvore
                if not path:
                    matches = glob.glob(os.path.join(base_dir, "**", "carta_grafica.*"), recursive=True)
                    if not matches and codigo:
                        matches = glob.glob(os.path.join(base_dir, "**", f"*{codigo}*"), recursive=True)
                    if matches:
                        path = matches[0]

            if path:
                if not os.path.isabs(path):
                    candidate = os.path.join(base_dir, path)
                    if os.path.exists(candidate):
                        path = candidate
                if os.path.exists(path):
                    try:
                        os.startfile(path)
                    except Exception:
                        webbrowser.open(path)
                else:
                    messagebox.showwarning("Abrir Carta Gráfica", f"Arquivo não encontrado:\n{path}")
            else:
                messagebox.showinfo("Abrir Carta Gráfica", "Nenhum arquivo vinculado ou localizado para esta mangueira.")
        except Exception as e:
            messagebox.showerror("Abrir Carta Gráfica", f"Erro ao abrir arquivo: {e}")

    frm_export_mang = tb.Frame(frm_mangueiras)
    frm_export_mang.grid(row=len(campos_mang)+2, column=0, columnspan=2, pady=6)
    tb.Button(frm_export_mang, text="Exportar Excel", bootstyle=INFO, command=lambda: exportar_tabela_excel("mangueiras")).pack(side="left", padx=6)
    tb.Button(frm_export_mang, text="Abrir Carta Gráfica", bootstyle=INFO, command=abrir_carta_grafica_mangueira_selecionada).pack(side="left", padx=6)
    tb.Button(frm_export_mang, text="Editar", bootstyle=WARNING, command=lambda: editar_item(tree_mang, "mangueiras")).pack(side="left", padx=6)
    tb.Button(frm_export_mang, text="Excluir", bootstyle=DANGER, command=lambda: excluir_item(tree_mang, "mangueiras")).pack(side="left", padx=6)

    # Funções para carregar treeviews
    def carregar_treeview():
        nonlocal tree, entries
        if not tree: return
        for i in tree.get_children():
            tree.delete(i)
        conn = get_conn()
        cur = conn.cursor()
        cur.execute("SELECT * FROM registros ORDER BY id DESC")
        for r in cur.fetchall():
            tree.insert("", "end", values=r)
        conn.close()
        atualizar_dropdowns(entries)

    def carregar_treeview_clientes():
        nonlocal tree_clientes
        if not tree_clientes: return
        for i in tree_clientes.get_children():
            tree_clientes.delete(i)
        conn = get_conn()
        cur = conn.cursor()
        cur.execute("SELECT * FROM clientes ORDER BY nome_curto ASC")
        for r in cur.fetchall():
            tree_clientes.insert("", "end", values=r)
        conn.close()
        atualizar_dropdowns(entries)

    def carregar_treeview_mangueiras():
        nonlocal tree_mang, entries
        if not tree_mang: return
        for i in tree_mang.get_children():
            tree_mang.delete(i)
        conn = get_conn()
        cur = conn.cursor()
        cur.execute("SELECT * FROM mangueiras ORDER BY codigo ASC")
        for r in cur.fetchall():
            tree_mang.insert("", "end", values=r)
        conn.close()
        atualizar_dropdowns(entries)

    # Carregar dados iniciais
    carregar_treeview()
    carregar_treeview_clientes()
    carregar_treeview_mangueiras()

    # Configurar pesos para redimensionamento
    frm_cad.grid_rowconfigure(len(campos)+1, weight=1)
    frm_cad.grid_columnconfigure(1, weight=1)
    frm_clientes.grid_rowconfigure(3, weight=1)
    frm_clientes.grid_columnconfigure(1, weight=1)
    frm_mangueiras.grid_rowconfigure(len(campos_mang)+1, weight=1)
    frm_mangueiras.grid_columnconfigure(1, weight=1)

    # Retornar root e funções globais
    globals()['carregar_treeview'] = carregar_treeview
    globals()['carregar_treeview_clientes'] = carregar_treeview_clientes
    globals()['carregar_treeview_mangueiras'] = carregar_treeview_mangueiras
    globals()['atualizar_dropdowns'] = atualizar_dropdowns
    globals()['excluir_item'] = excluir_item
    globals()['editar_item'] = editar_item

    return root

# ---------------- Main ----------------
if __name__ == "__main__":
    print("Iniciando sistema de mangueiras...")
    try:
        app = montar_interface()
        print("Interface criada com sucesso! Iniciando loop principal...")
        app.mainloop()
    except Exception as e:
        print(f"Erro ao iniciar o sistema: {e}")
        import traceback
        traceback.print_exc()