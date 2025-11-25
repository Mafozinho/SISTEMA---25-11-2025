# sistema_mangueiras_completo.py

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
from ttkbootstrap.constants import *

# Imports para manipulação de dados
import pandas as pd

# Imports para dashboard e gráficos
try:
    import matplotlib.pyplot as plt
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk
    matplotlib_available = True
except ImportError:
    matplotlib_available = False
    print("Aviso: matplotlib não está instalado. Gráficos não estarão disponíveis.")

# Imports para geração de documentos
from docx import Document
from docx.shared import Pt, Inches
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
MANGUEIRA_DOCS_DIR = "mangueiras_docs"
WORD_TEMPLATE = "modelo_certificado.docx"  # modelo com placeholders
SUMATRA_PATH = r"C:\Program Files\SumatraPDF\SumatraPDF.exe"
PRINTER_NAME = "ELGINL-42"
BYLABEL_EXE = r"C:\Users\João Vitor Mafort\Downloads\software-bylabel-elgin-l42\software-bylabel-elgin-l42\Software BYLabel Versão 3.7.exe"
BYLABEL_ALWAYS = True
BYLABEL_DEFAULT_BYL = r"C:\Users\João Vitor Mafort\Downloads\ETIQUETA HALLIBURTON HOSES.BYL"

os.makedirs(QR_DIR, exist_ok=True)
os.makedirs(ETIQUETA_DIR, exist_ok=True)
os.makedirs(CERT_DIR, exist_ok=True)
os.makedirs(MANGUEIRA_DOCS_DIR, exist_ok=True)

# global root placeholder (será definido em montar_interface)
root = None

# ---------------- Organização de Subpastas (Cliente/PO/PTS) -----------------
def _sanitize_name(name: str) -> str:
    """Sanitiza nomes de pastas para Windows, mantendo alfanumérico, espaço, '-', '_'"""
    s = str(name or "").strip()
    s = "".join(c for c in s if c.isalnum() or c in (" ", "-", "_"))
    return s or "DESCONHECIDO"

def criar_estrutura_pastas(cliente: str, po: str, pts: str):
    """Cria e retorna paths organizados por tipo: certificados, qr_codes, etiquetas."""
    cliente_clean = _sanitize_name(cliente)
    po_clean = _sanitize_name(po)
    pts_clean = _sanitize_name(pts)

    base_dir_map = {
        'certificados': CERT_DIR,
        'qr_codes': QR_DIR,  # mantém compatibilidade com raiz existente 'qrcodes'
        'etiquetas': ETIQUETA_DIR,
    }

    paths = {}
    for tipo, base_root in base_dir_map.items():
        path = os.path.join(base_root, cliente_clean, po_clean, pts_clean)
        try:
            os.makedirs(path, exist_ok=True)
        except Exception:
            # Em caso de erro na criação, ainda retornamos caminho alvo
            pass
        paths[tipo] = path
    return paths

def salvar_arquivo_organizado(tipo: str, cliente: str, po: str, pts: str, filename: str, conteudo: bytes = None, copiar_de: str = None):
    """
    Salva um arquivo no caminho organizado por Cliente/PO/PTS.
    - tipo: 'certificados' | 'qr_codes' | 'etiquetas'
    - filename: nome do arquivo a salvar
    - conteudo: bytes para escrita direta (opcional)
    - copiar_de: caminho fonte para copiar (opcional)
    Retorna o caminho de destino (string) ou None em caso de falha.
    """
    try:
        paths = criar_estrutura_pastas(cliente, po, pts)
        dest_base = paths.get(tipo)
        if not dest_base:
            return None
        dest_path = os.path.join(dest_base, filename)
        if copiar_de and os.path.exists(copiar_de):
            import shutil
            shutil.copy2(copiar_de, dest_path)
        elif conteudo is not None:
            with open(dest_path, 'wb') as f:
                f.write(conteudo)
        return dest_path
    except Exception as e:
        print(f"Erro ao salvar arquivo organizado: {e}")
        return None

# ---------------- Funções de Dashboard e Relatórios -----------------
def criar_dashboard_frame(parent):
    """Dashboard aprimorado com filtros, KPIs, gráficos interativos e acessibilidade"""
    dashboard_frame = tb.LabelFrame(parent, text="📊 Dashboard", padding=12)

    # Layout responsivo: 2 colunas (filtros à esquerda, conteúdo à direita)
    dashboard_frame.grid_columnconfigure(0, weight=0, minsize=280)
    dashboard_frame.grid_columnconfigure(1, weight=1)
    dashboard_frame.grid_rowconfigure(0, weight=1)

    # Estado e variáveis de personalização
    periodo_var = tk.StringVar(value="12m")
    cliente_var = tk.StringVar(value="Todos")
    auto_update_var = tk.BooleanVar(value=False)
    update_interval_var = tk.IntVar(value=60)
    alto_contraste_var = tk.BooleanVar(value=False)
    font_scale_var = tk.DoubleVar(value=1.0)

    # --- Filtros/Personalização (lado esquerdo)
    filtros_frame = tb.LabelFrame(dashboard_frame, text="Filtros & Personalização", padding=10)
    filtros_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10), pady=4)

    tb.Label(filtros_frame, text="Período").grid(row=0, column=0, sticky="w")
    periodo_cb = tb.Combobox(filtros_frame, textvariable=periodo_var,
                             values=["3m", "6m", "12m", "24m", "Tudo"], width=10)
    periodo_cb.grid(row=0, column=1, sticky="w", padx=6, pady=2)

    # Carregar clientes para filtro
    clientes = ["Todos"]
    try:
        conn_cli = get_conn()
        cur_cli = conn_cli.cursor()
        cur_cli.execute("SELECT DISTINCT cliente FROM registros WHERE cliente IS NOT NULL AND cliente <> '' ORDER BY cliente ASC")
        clientes += [r[0] for r in cur_cli.fetchall()]
        conn_cli.close()
    except Exception:
        pass

    tb.Label(filtros_frame, text="Cliente").grid(row=1, column=0, sticky="w")
    cliente_cb = tb.Combobox(filtros_frame, textvariable=cliente_var, values=clientes, width=25)
    cliente_cb.grid(row=1, column=1, sticky="w", padx=6, pady=2)

    tb.Checkbutton(filtros_frame, text="Atualização automática", variable=auto_update_var).grid(row=2, column=0, columnspan=2, sticky="w", pady=(8,2))
    tb.Label(filtros_frame, text="Intervalo (s)").grid(row=3, column=0, sticky="w")
    tb.Spinbox(filtros_frame, textvariable=update_interval_var, from_=10, to=600, width=8).grid(row=3, column=1, sticky="w", padx=6)

    tb.Label(filtros_frame, text="Tamanho da fonte").grid(row=4, column=0, sticky="w", pady=(8,0))
    tb.Scale(filtros_frame, orient="horizontal", from_=0.8, to=1.6, variable=font_scale_var).grid(row=4, column=1, sticky="we", padx=6)

    tb.Checkbutton(filtros_frame, text="Alto contraste", variable=alto_contraste_var).grid(row=5, column=0, columnspan=2, sticky="w", pady=(8,2))

    btns_frame = tb.Frame(filtros_frame)
    btns_frame.grid(row=6, column=0, columnspan=2, pady=(8,2))

    # --- Conteúdo (KPIs + gráficos)
    conteudo_frame = tb.Frame(dashboard_frame)
    conteudo_frame.grid(row=0, column=1, sticky="nsew")
    conteudo_frame.grid_columnconfigure(0, weight=1)

    kpi_frame = tb.Frame(conteudo_frame)
    kpi_frame.grid(row=0, column=0, sticky="ew")
    for i in range(3):
        kpi_frame.grid_columnconfigure(i, weight=1)

    # KPI cards
    kpi_pts = tb.LabelFrame(kpi_frame, text="PTS no Período", padding=12, bootstyle=SUCCESS)
    kpi_cli = tb.LabelFrame(kpi_frame, text="Clientes Únicos", padding=12, bootstyle=INFO)
    kpi_total = tb.LabelFrame(kpi_frame, text="Total de Registros", padding=12, bootstyle=PRIMARY)
    kpi_pts.grid(row=0, column=0, sticky="ew", padx=6, pady=6)
    kpi_cli.grid(row=0, column=1, sticky="ew", padx=6, pady=6)
    kpi_total.grid(row=0, column=2, sticky="ew", padx=6, pady=6)

    kpi_pts_val = tb.Label(kpi_pts, text="0", font=("Arial", 20, "bold"))
    kpi_cli_val = tb.Label(kpi_cli, text="0", font=("Arial", 20, "bold"))
    kpi_total_val = tb.Label(kpi_total, text="0", font=("Arial", 20, "bold"))
    kpi_pts_val.pack()
    kpi_cli_val.pack()
    kpi_total_val.pack()

    # Top clientes
    top_frame = tb.LabelFrame(conteudo_frame, text="Top 5 Clientes", padding=10)
    top_frame.grid(row=1, column=0, sticky="ew", padx=6, pady=6)
    top_list = tb.Treeview(top_frame, columns=("Cliente", "Total"), show="headings", bootstyle="info-table", height=5)
    top_list.heading("Cliente", text="Cliente")
    top_list.heading("Total", text="Total")
    top_list.column("Cliente", anchor="w")
    top_list.column("Total", width=80, anchor="center")
    top_list.pack(fill="x")

    # Gráficos
    graficos_frame = tb.LabelFrame(conteudo_frame, text="Gráficos", padding=10)
    graficos_frame.grid(row=2, column=0, sticky="nsew", padx=6, pady=6)
    conteudo_frame.grid_rowconfigure(2, weight=1)

    canvas = None
    toolbar = None

    def apply_accessibility():
        # Fonte (tk scaling) e alto contraste (tema)
        try:
            dashboard_frame.tk.call('tk', 'scaling', font_scale_var.get())
        except Exception:
            pass
        if alto_contraste_var.get():
            try:
                tb.Style().theme_use('darkly')
            except Exception:
                pass
        else:
            try:
                tb.Style().theme_use('superhero')
            except Exception:
                pass

    def get_period_condition():
        per = periodo_var.get()
        if per == "Tudo":
            return None
        try:
            months = int(per.replace('m', ''))
        except Exception:
            months = 12
        return months

    def carregar_dados():
        # Monta consulta com filtros
        conn = get_conn()
        cur = conn.cursor()
        where = []
        params = []
        months = get_period_condition()
        if months:
            where.append("data_iso >= date('now', ?) ")
            params.append(f"-{months} months")
        cli = cliente_var.get().strip()
        if cli and cli != "Todos":
            where.append("cliente = ?")
            params.append(cli)
        where_sql = (" WHERE " + " AND ".join(where)) if where else ""

        # KPIs
        cur.execute(f"SELECT COUNT(*) FROM registros{where_sql}", params)
        pts_periodo = cur.fetchone()[0]

        cur.execute(f"SELECT COUNT(DISTINCT cliente) FROM registros{where_sql}", params)
        clientes_unicos = cur.fetchone()[0]

        cur.execute("SELECT COUNT(*) FROM registros")
        total_registros = cur.fetchone()[0]

        # Top 5 clientes
        cur.execute(f"SELECT cliente, COUNT(*) as total FROM registros{where_sql} GROUP BY cliente ORDER BY total DESC LIMIT 5", params)
        top = cur.fetchall()

        # Dados mensais
        cur.execute(f"""
            SELECT strftime('%Y-%m', data_iso) as mes, COUNT(*) as total
            FROM registros
            {where_sql if where_sql else ''}
            GROUP BY mes
            ORDER BY mes
        """, params)
        dados_mensais = cur.fetchall()
        conn.close()
        return pts_periodo, clientes_unicos, total_registros, top, dados_mensais

    def render():
        # Atualiza KPIs e listas
        pts_p, cli_u, tot_r, top, dados = carregar_dados()
        kpi_pts_val.config(text=str(pts_p))
        kpi_cli_val.config(text=str(cli_u))
        kpi_total_val.config(text=str(tot_r))

        for r in top_list.get_children():
            top_list.delete(r)
        for (cliente, total) in top:
            top_list.insert("", "end", values=(cliente, total))

        # Gráfico
        if matplotlib_available:
            try:
                if dados:
                    meses = [row[0] for row in dados]
                    totais = [row[1] for row in dados]
                    fig, ax = plt.subplots(figsize=(10, 4))
                    ax.plot(meses, totais, marker='o', color='#2a9d8f')
                    ax.fill_between(meses, totais, alpha=0.2, color='#2a9d8f')
                    ax.set_xlabel('Mês')
                    ax.set_ylabel('PTS')
                    ax.set_title('Produção no Período Selecionado')
                    ax.tick_params(axis='x', rotation=45)

                    nonlocal canvas, toolbar
                    for child in graficos_frame.winfo_children():
                        child.destroy()
                    canvas = FigureCanvasTkAgg(fig, master=graficos_frame)
                    canvas.draw()
                    canvas.get_tk_widget().pack(fill="both", expand=True)
                    try:
                        toolbar = NavigationToolbar2Tk(canvas, graficos_frame)
                        toolbar.update()
                    except Exception:
                        toolbar = None
                else:
                    for child in graficos_frame.winfo_children():
                        child.destroy()
                    tb.Label(graficos_frame, text="Nenhum dado para o período/cliente selecionado").pack(pady=12)
            except Exception as e:
                for child in graficos_frame.winfo_children():
                    child.destroy()
                tb.Label(graficos_frame, text=f"Erro ao criar gráficos: {str(e)}", bootstyle=DANGER).pack(pady=12)
        else:
            for child in graficos_frame.winfo_children():
                child.destroy()
            tb.Label(graficos_frame, text="Matplotlib não está instalado.").pack(pady=12)

    def aplicar_filtros():
        apply_accessibility()
        render()

    def limpar_filtros():
        periodo_var.set("12m")
        cliente_var.set("Todos")
        auto_update_var.set(False)
        update_interval_var.set(60)
        alto_contraste_var.set(False)
        font_scale_var.set(1.0)
        apply_accessibility()
        render()

    tb.Button(btns_frame, text="Aplicar Filtros", bootstyle=PRIMARY, command=aplicar_filtros).pack(side="left", padx=4)
    tb.Button(btns_frame, text="Limpar", bootstyle=SECONDARY, command=limpar_filtros).pack(side="left", padx=4)

    def exportar_excel_periodo():
        try:
            conn = get_conn()
            where = []
            params = []
            months = get_period_condition()
            if months:
                where.append("data_iso >= date('now', ?) ")
                params.append(f"-{months} months")
            cli = cliente_var.get().strip()
            if cli and cli != "Todos":
                where.append("cliente = ?")
                params.append(cli)
            where_sql = (" WHERE " + " AND ".join(where)) if where else ""
            df = pd.read_sql_query(f"""
                SELECT strftime('%Y-%m', data_iso) as mes, cliente, COUNT(*) as total_pts
                FROM registros
                {where_sql}
                GROUP BY mes, cliente
                ORDER BY mes, total_pts DESC
            """, conn, params=params)
            conn.close()

            if not df.empty:
                filename = filedialog.asksaveasfilename(
                    defaultextension=".xlsx",
                    filetypes=[("Excel files", "*.xlsx")],
                    title="Salvar Relatório do Período",
                )
                if filename:
                    df.to_excel(filename, index=False)
                    messagebox.showinfo("Sucesso", f"Relatório exportado com sucesso!\n{filename}")
            else:
                messagebox.showwarning("Aviso", "Nenhum dado disponível para exportação")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao exportar relatório: {str(e)}")

    tb.Button(btns_frame, text="Exportar Excel", bootstyle=SUCCESS, command=exportar_excel_periodo).pack(side="left", padx=4)

    # Atualização automática
    def tick_update():
        if auto_update_var.get():
            render()
            dashboard_frame.after(update_interval_var.get() * 1000, tick_update)
    dashboard_frame.after(update_interval_var.get() * 1000, tick_update)

    # Inicializa
    apply_accessibility()
    render()
    return dashboard_frame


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
                pressao_teste TEXT,
                norma TEXT,
                carta_grafica_path TEXT
            )
        """)
    # Migração de esquema: adicionar colunas novas se faltarem
    # registros.responsavel_teste, registros.data_teste
    try:
        cur.execute("PRAGMA table_info(registros)")
        cols_reg = {row[1] for row in cur.fetchall()}
        if 'responsavel_teste' not in cols_reg:
            cur.execute("ALTER TABLE registros ADD COLUMN responsavel_teste TEXT")
        if 'data_teste' not in cols_reg:
            cur.execute("ALTER TABLE registros ADD COLUMN data_teste TEXT")
    except Exception as e:
        print(f"Aviso: migração de registros falhou: {e}")

    # migrações da tabela mangueiras
    try:
        cur.execute("PRAGMA table_info(mangueiras)")
        cols_mang = {row[1] for row in cur.fetchall()}
        if 'norma' not in cols_mang:
            cur.execute("ALTER TABLE mangueiras ADD COLUMN norma TEXT")
        if 'carta_grafica_path' not in cols_mang:
            cur.execute("ALTER TABLE mangueiras ADD COLUMN carta_grafica_path TEXT")
    except Exception as e:
        print(f"Aviso: migração de mangueiras falhou: {e}")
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
    """Gera QR code e salva na estrutura organizada: qrcodes/{CLIENTE}/{PO}/{PTS}/{PTS}.png"""
    # Obter cliente e PO para o PTS
    cliente = ""; po = ""
    try:
        conn = get_conn()
        cur = conn.cursor()
        cur.execute("SELECT cliente, po FROM registros WHERE pts = ?", (pts_code,))
        row = cur.fetchone()
        conn.close()
        if row:
            cliente, po = row
    except Exception:
        pass

    if cliente or po:
        filename = f"{pts_code}.png"
        dest = salvar_arquivo_organizado('qr_codes', cliente, po, pts_code, filename)
        if dest:
            img = qrcode.make(pts_code)
            img.save(dest)
            return dest

    # Fallback para raiz se não encontrar cliente/po
    filepath = os.path.join(QR_DIR, f"{pts_code}.png")
    img = qrcode.make(pts_code)
    img.save(filepath)
    return filepath

# ---------------- Sincronização em tempo real (PTS principal ↔ Visualização completa) ----------------
sync_last_version = None
sync_subscribers = {}

def ensure_sync_meta_and_triggers():
    try:
        conn = get_conn(); cur = conn.cursor()
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS sync_meta (
              id INTEGER PRIMARY KEY CHECK (id=1),
              version INTEGER DEFAULT 0,
              last_change TEXT
            )
            """
        )
        cur.execute("SELECT COUNT(*) FROM sync_meta WHERE id=1")
        if (cur.fetchone() or [0])[0] == 0:
            cur.execute("INSERT INTO sync_meta (id, version, last_change) VALUES (1, 0, datetime('now'))")
        # Triggers: INSERT/UPDATE/DELETE em registros
        cur.execute("SELECT name FROM sqlite_master WHERE type='trigger' AND name='trg_registros_ins'")
        if not cur.fetchone():
            cur.execute(
                """
                CREATE TRIGGER trg_registros_ins AFTER INSERT ON registros
                BEGIN
                  UPDATE sync_meta SET version = version + 1, last_change = datetime('now') WHERE id=1;
                END;
                """
            )
        cur.execute("SELECT name FROM sqlite_master WHERE type='trigger' AND name='trg_registros_upd'")
        if not cur.fetchone():
            cur.execute(
                """
                CREATE TRIGGER trg_registros_upd AFTER UPDATE ON registros
                BEGIN
                  UPDATE sync_meta SET version = version + 1, last_change = datetime('now') WHERE id=1;
                END;
                """
            )
        cur.execute("SELECT name FROM sqlite_master WHERE type='trigger' AND name='trg_registros_del'")
        if not cur.fetchone():
            cur.execute(
                """
                CREATE TRIGGER trg_registros_del AFTER DELETE ON registros
                BEGIN
                  UPDATE sync_meta SET version = version + 1, last_change = datetime('now') WHERE id=1;
                END;
                """
            )
        conn.commit(); conn.close()
    except Exception:
        try:
            conn.close()
        except Exception:
            pass

def get_sync_version():
    try:
        conn = get_conn(); cur = conn.cursor()
        cur.execute("SELECT version FROM sync_meta WHERE id=1")
        row = cur.fetchone(); conn.close()
        return row[0] if row else None
    except Exception:
        try:
            conn.close()
        except Exception:
            pass
        return None

def register_sync_callback(name, refresh_func, get_yview=None, set_yview=None):
    sync_subscribers[name] = {
        'refresh': refresh_func,
        'get_yview': get_yview,
        'set_yview': set_yview,
    }

def unregister_sync_callback(name):
    if name in sync_subscribers:
        del sync_subscribers[name]

def refresh_main_pts_preserve_state():
    top_frac = None
    try:
        if tree_pts and tree_pts.winfo_ismapped():
            top_frac = tree_pts.yview()[0]
    except Exception:
        pass
    try:
        carregar_treeview()
    except Exception:
        pass
    try:
        if top_frac is not None:
            tree_pts.yview_moveto(top_frac)
    except Exception:
        pass

def start_sync_polling(root, interval_ms=2000):
    def _poll():
        global sync_last_version
        try:
            v = get_sync_version()
            if v is not None and v != sync_last_version:
                refresh_main_pts_preserve_state()
                for name, cfg in list(sync_subscribers.items()):
                    try:
                        y = None
                        if cfg.get('get_yview'):
                            try:
                                y = cfg['get_yview']()
                            except Exception:
                                y = None
                        cfg['refresh']()
                        if y is not None and cfg.get('set_yview'):
                            try:
                                cfg['set_yview'](y)
                            except Exception:
                                pass
                    except Exception:
                        pass
                sync_last_version = v
        except Exception:
            pass
        finally:
            try:
                root.after(interval_ms, _poll)
            except Exception:
                pass
    try:
        sync_last_version = get_sync_version()
    except Exception:
        sync_last_version = None
    root.after(interval_ms, _poll)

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
    "{COMPRIMENTO_MM}": ("Arial", 10, False),
    "{RESPONSAVEL_TESTE}": ("Arial", 10, True),
    "{DATA_TESTE}": ("Arial", 10, True)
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
    # Obter carta gráfica separadamente para evitar dependência da ordem das colunas
    cur.execute("SELECT carta_grafica_path FROM mangueiras WHERE codigo = ?", (reg.get('mangueira_tipo',''),))
    res_carta = cur.fetchone()
    carta_path = res_carta[0] if res_carta else None
    conn.close()

    doc = Document(WORD_TEMPLATE)

    # Norma: usa valor do registro, se vazio tenta da mangueira
    norma_final = reg.get('norma','')
    try:
        if (not norma_final) and mg and len(mg) > 9:
            norma_final = mg[9] or ''
    except Exception:
        pass

    placeholders = {
        "{PTS}": reg.get('pts',''),
        "{DATA}": reg.get('data_iso','').split(' ')[0] if reg.get('data_iso') else datetime.now().date().isoformat(),
        "{MANGUEIRA}": reg.get('mangueira_tipo',''),
        "{TERMINAL_1}": reg.get('terminal_1',''),
        "{TERMINAL_2}": reg.get('terminal_2',''),
        "{COMPRIMENTO_MM}": str(reg.get('comprimento_mm','')),
        "{NORMA}": norma_final,
        "{CLIENTE}": cliente_full,
        "{PO}": reg.get('po',''),
        "{NF}": reg.get('nf',''),
        "{COD_MANG_MONTADA}": reg.get('cod_mang_montada',''),
        "{RESPONSAVEL_TESTE}": reg.get('responsavel_teste',''),
        "{DATA_TESTE}": reg.get('data_teste','')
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

    # Salvar usando estrutura organizada
    cliente = reg.get('cliente', '')
    po = reg.get('po', '')
    pts = reg.get('pts', '')
    word_filename = f"{pts}_certificado.docx"
    word_path = salvar_arquivo_organizado('certificados', cliente, po, pts, word_filename)
    if not word_path:
        # Fallback
        word_path = os.path.join(CERT_DIR, word_filename)
    # Se houver carta gráfica:
    try:
        if carta_path and os.path.exists(carta_path):
            ext = os.path.splitext(carta_path)[1].lower()
            if ext in (".png", ".jpg", ".jpeg"):
                doc.add_paragraph("Carta Gráfica:")
                doc.add_picture(carta_path, width=Inches(6))
            else:
                # copia o arquivo para junto do certificado (mesma pasta organizada)
                try:
                    dest_carta_name = f"{reg.get('pts','')}_carta_graphica{ext}"
                    salvar_arquivo_organizado('certificados', reg.get('cliente',''), reg.get('po',''), reg.get('pts',''), dest_carta_name, copiar_de=carta_path)
                except Exception:
                    pass
    except Exception:
        pass

    doc.save(word_path)

    pdf_filename = f"{pts}_certificado.pdf"
    pdf_path = salvar_arquivo_organizado('certificados', cliente, po, pts, pdf_filename)
    if not pdf_path:
        pdf_path = os.path.join(CERT_DIR, pdf_filename)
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
    cliente = reg.get('cliente', '')
    po = reg.get('po', '')
    # Buscar norma da mangueira se não vier no registro
    norma_label = reg.get('norma','')
    try:
        if not norma_label:
            conn = get_conn(); cur = conn.cursor()
            cur.execute("SELECT norma FROM mangueiras WHERE codigo = ?", (reg.get('mangueira_tipo',''),))
            row = cur.fetchone(); conn.close()
            if row and row[0]:
                norma_label = row[0]
    except Exception:
        try:
            conn.close()
        except Exception:
            pass
    # Caminho organizado
    filename = f"{pts}_etiqueta.pdf"
    arquivo = salvar_arquivo_organizado('etiquetas', cliente, po, pts, filename)
    if not arquivo:
        arquivo = os.path.join(ETIQUETA_DIR, filename)
    width, height = (200,100)
    c = canvas.Canvas(arquivo, pagesize=(width,height))
    c.setFont("Helvetica-Bold",10)
    c.drawString(8,80,f"PTS: {pts}")
    c.drawString(8,65,f"Cliente: {reg.get('cliente','')}")
    c.drawString(8,50,f"PO: {reg.get('po','')}")
    c.drawString(8,35,f"NF: {reg.get('nf','')}")
    try:
        c.setFont("Helvetica",9)
        c.drawString(8,20,f"Norma: {norma_label}")
    except Exception:
        pass
    # Tentar QR no caminho organizado
    try:
        paths = criar_estrutura_pastas(cliente, po, pts)
        qr_path = os.path.join(paths['qr_codes'], f"{pts}.png")
    except Exception:
        qr_path = os.path.join(QR_DIR, f"{pts}.png")
    if not os.path.exists(qr_path):
        qr_path = os.path.join(QR_DIR, f"{pts}.png")
    if os.path.exists(qr_path):
        try:
            c.drawImage(qr_path,150,25,width=40,height=40)
        except Exception:
            pass
    c.save()
    return arquivo

# ---------------- Impressão direta no Windows (sem SumatraPDF) ----------------
def imprimir_pdf_printer(pdf_path, printer_name=PRINTER_NAME, copies=1):
    """Imprime o PDF diretamente usando a impressora do Windows.

    Tenta imprimir para a impressora especificada (por ex.: "ELGINL-42" ou "ByLabel").
    Caso não encontre a impressora ou falhe o método "printto", usa a ação "print" (padrão do Windows).
    Requer pywin32 (win32api/win32print); se não estiver disponível, tenta com os.startfile.
    """
    copies = max(1, int(copies) if str(copies).isdigit() else 1)
    try:
        import win32print
        import win32api
        # lista de impressoras disponíveis
        try:
            printers = [p[2] for p in win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS)]
        except Exception:
            printers = []

        # candidatos conhecidos
        candidates = [printer_name, "ELGINL-42", "ELGIN L-42", "ByLabel", "BYLABEL", "Operacional"]
        target = None
        for cand in candidates:
            if cand and cand in printers:
                target = cand
                break
        # fallback: mantém o informado mesmo que não esteja na lista
        if not target:
            target = printer_name or ""

        for _ in range(copies):
            try:
                # usa o verbo printto para direcionar à impressora alvo
                win32api.ShellExecute(0, "printto", pdf_path, f'"{target}"', ".", 0)
            except Exception:
                # fallback: imprime na impressora padrão
                win32api.ShellExecute(0, "print", pdf_path, None, ".", 0)
    except ImportError:
        # pywin32 não disponível: tenta imprimir com o mecanismo padrão do Windows
        for _ in range(copies):
            try:
                os.startfile(pdf_path, "print")
            except Exception as e:
                raise RuntimeError(f"Falha ao imprimir sem pywin32: {e}")

# ---------------- Impressão via Software ByLabel (.BYL) ----------------
def imprimir_bylabel(byl_path, printer_name=PRINTER_NAME, copies=1, exe_path=BYLABEL_EXE):
    """Tenta imprimir um arquivo .BYL usando o ByLabel.

    Estratégia:
    - Primeiro tenta o verbo 'printto' com o arquivo .BYL, direcionando para 'printer_name'.
    - Se falhar, tenta 'print' (impressora padrão do ByLabel).
    - Se falhar, abre o arquivo com 'open' para impressão manual.
    - Se 'exe_path' existir, força o aplicativo a abrir antes de tentar imprimir (algumas versões registram verbos após primeira execução).
    """
    copies = max(1, int(copies) if str(copies).isdigit() else 1)
    if not os.path.isfile(byl_path):
        raise FileNotFoundError(f"Arquivo .BYL não encontrado: {byl_path}")
    try:
        import win32api
        import win32print
    except ImportError:
        # Sem pywin32: tenta abrir para o usuário imprimir manualmente
        os.startfile(byl_path)
        return

    # opcional: abrir o ByLabel uma vez
    if exe_path and os.path.isfile(exe_path):
        try:
            win32api.ShellExecute(0, "open", exe_path, None, ".", 0)
        except Exception:
            pass

    for _ in range(copies):
        try:
            win32api.ShellExecute(0, "printto", byl_path, f'"{printer_name}"', ".", 0)
        except Exception:
            try:
                win32api.ShellExecute(0, "print", byl_path, None, ".", 0)
            except Exception:
                # Último recurso: abrir o arquivo
                win32api.ShellExecute(0, "open", byl_path, None, ".", 0)

# ---------------- DB operations ----------------
def salvar_registro(mangueira_tipo, terminal_1, terminal_2, comprimento_mm, norma, cliente, po, nf,
                    cod_mang_montada='', responsavel_teste='', data_teste='',
                    gerar_certificado=True, gerar_qr=True, gerar_etiqueta=True,
                    imprimir=False):
    try:
        comprimento_mm = int(comprimento_mm)
    except ValueError:
        raise ValueError("Comprimento deve ser um número inteiro.")

    pts = gerar_pts_aleatorio()
    data_iso = datetime.now().isoformat(sep=' ', timespec='seconds')
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("""INSERT INTO registros 
        (data_iso,mangueira_tipo,terminal_1,terminal_2,comprimento_mm,norma,cliente,po,nf,pts,cod_mang_montada,responsavel_teste,data_teste)
        VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
        (data_iso,mangueira_tipo,terminal_1,terminal_2,comprimento_mm,norma,cliente,po,nf,pts,cod_mang_montada,responsavel_teste,data_teste))
    conn.commit()
    conn.close()

    reg = {'pts': pts,'mangueira_tipo': mangueira_tipo,'terminal_1': terminal_1,'terminal_2': terminal_2,
           'comprimento_mm': comprimento_mm,'norma': norma,'cliente': cliente,'po': po,'nf': nf,
           'cod_mang_montada': cod_mang_montada,'data_iso': data_iso,
           'responsavel_teste': responsavel_teste, 'data_teste': data_teste}
    etiqueta_pdf_path = None
    if gerar_qr:
        try:
            gerar_qrcode(pts)
        except Exception:
            pass
    if gerar_etiqueta:
        try:
            etiqueta_pdf_path = gerar_etiqueta_pdf(reg)
        except Exception:
            etiqueta_pdf_path = None
    if gerar_certificado:
        try:
            gerar_certificado_word_pdf(reg)
        except Exception:
            pass

    if imprimir:
        try:
            if BYLABEL_ALWAYS and os.path.isfile(BYLABEL_DEFAULT_BYL):
                imprimir_bylabel(BYLABEL_DEFAULT_BYL, printer_name=PRINTER_NAME, copies=1)
            elif etiqueta_pdf_path:
                imprimir_pdf_printer(etiqueta_pdf_path)
        except Exception as e:
            messagebox.showwarning("Aviso de Impressão", f"Falha na impressão: {e}")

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

def salvar_mangueira(dados, atualizar_tree_mangueiras, carta_path=None):
    if not dados[0]:
        return
    # Validação adicional: Norma obrigatória
    try:
        idx_norma = -1
        # Campos na ordem de campos_mang definida: última posição é 'Norma'
        idx_norma = len(dados) - 1
        if not dados[idx_norma].strip():
            messagebox.showwarning("Aviso", "O campo 'Norma' é obrigatório.")
            return
    except Exception:
        pass
    conn = get_conn()
    cur = conn.cursor()
    try:
        cur.execute(
            """
            INSERT INTO mangueiras(
                codigo,max_pressao_trabalho,min_pressao_ruptura,diametro,
                min_raio_curvatura,gama_temperatura,peso_metro,pressao_teste,
                norma, carta_grafica_path
            ) VALUES (?,?,?,?,?,?,?,?,?,?)
            """,
            (*dados, carta_path)
        )
        conn.commit()
        # Se um arquivo foi selecionado, copiar para pasta organizada e atualizar caminho no banco
        try:
            if carta_path and os.path.exists(carta_path):
                salvar_carta_grafica(dados[0], carta_path)
        except Exception:
            pass
        messagebox.showinfo("Sucesso", "Mangueira salva!")
        atualizar_tree_mangueiras()
    except sqlite3.IntegrityError:
        messagebox.showwarning("Aviso", "Código já existe!")
    finally:
        conn.close()

def salvar_carta_grafica(codigo_mangueira: str, arquivo_origem: str) -> str:
    """Copia a carta gráfica para pasta organizada da mangueira e grava caminho no banco.
    Retorna caminho de destino."""
    if not codigo_mangueira or not arquivo_origem or not os.path.exists(arquivo_origem):
        return ""
    # Destino: mangueiras_docs/{codigo}/
    pasta = os.path.join(MANGUEIRA_DOCS_DIR, _sanitize_name(codigo_mangueira))
    os.makedirs(pasta, exist_ok=True)
    ext = os.path.splitext(arquivo_origem)[1].lower()
    nome_dest = f"carta_grafica{ext}"
    dest = os.path.join(pasta, nome_dest)
    try:
        import shutil
        shutil.copy2(arquivo_origem, dest)
    except Exception:
        return ""
    # Atualizar banco
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("UPDATE mangueiras SET carta_grafica_path = ? WHERE codigo = ?", (dest, codigo_mangueira))
    conn.commit()
    conn.close()
    return dest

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
        # Busca o registro completo do DB para independência da ordem/colunas da UI
        try:
            conn = get_conn(); cur = conn.cursor()
            cur.execute(
                "SELECT id, data_iso, mangueira_tipo, terminal_1, terminal_2, comprimento_mm, norma, cliente, po, nf, pts, cod_mang_montada, responsavel_teste, data_teste FROM registros WHERE id = ?",
                (item_id,)
            )
            row = cur.fetchone(); conn.close()
            if not row:
                messagebox.showerror("Erro", "Registro não encontrado no banco.")
                return
            reg_data = {
                'id': row[0],
                'data_iso': row[1] or '',
                'mangueira_tipo': row[2] or '',
                'terminal_1': row[3] or '',
                'terminal_2': row[4] or '',
                'comprimento_mm': row[5] or '',
                'norma': row[6] or '',
                'cliente': row[7] or '',
                'po': row[8] or '',
                'nf': row[9] or '',
                'pts': row[10] or '',
                'cod_mang_montada': row[11] or '',
                'responsavel_teste': row[12] or '',
                'data_teste': row[13] or '',
            }
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao carregar registro: {e}")
            return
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
            'pressao_teste': item[8] if len(item) > 8 else '',
            'norma': item[9] if len(item) > 9 else '',
            'carta_grafica_path': item[10] if len(item) > 10 else ''
        }

    pop = tb.Toplevel(root)
    pop.title(f"Editar {tabela[:-1].capitalize()}")
    pop.geometry("520x640" if tabela == "registros" else "520x420")
    pop.transient(root)
    pop.grab_set()

    entries_pop = {}

    if tabela == "registros":
        campos_edicao = {
            "Mangueira": ('mangueira_tipo', get_mangueiras()),
            "Terminal 1": ('terminal_1', None),
            "Terminal 2": ('terminal_2', None),
            "Comprimento mm": ('comprimento_mm', None),
            "Cliente": ('cliente', get_clientes()),
            "PO": ('po', None),
            "NF": ('nf', None),
            "Cód Mang Montada": ('cod_mang_montada', None),
            "Responsável Teste": ('responsavel_teste', None),
            "Data Teste": ('data_teste', None)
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
                comprimento = int(entries_pop["comprimento_mm"].get())
            except ValueError:
                messagebox.showwarning("Erro", "Comprimento deve ser um número inteiro.")
                conn.close()
                return

            try:
                cur.execute("""UPDATE registros SET 
                                mangueira_tipo=?, terminal_1=?, terminal_2=?, comprimento_mm=?, 
                                cliente=?, po=?, nf=?, cod_mang_montada=?, responsavel_teste=?, data_teste=? 
                            WHERE id=?""",
                            (entries_pop["mangueira_tipo"].get(),
                             entries_pop["terminal_1"].get(),
                             entries_pop["terminal_2"].get(),
                             comprimento,
                             entries_pop["cliente"].get(),
                             entries_pop["po"].get(),
                             entries_pop["nf"].get(),
                             entries_pop["cod_mang_montada"].get(),
                             entries_pop["responsavel_teste"].get(),
                             entries_pop["data_teste"].get(),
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
        # Clientes: mantém os botões na próxima linha após os campos de entrada
        btn_frame_pop.grid(row=len(campos), column=0, columnspan=2, pady=10, sticky="w")

        tb.Button(btn_frame_pop,text="💾 Salvar",bootstyle=SUCCESS,command=salvar_pop).pack(side="left",padx=10)
        tb.Button(btn_frame_pop,text="❌ Excluir",bootstyle=DANGER,
                      command=lambda: excluir_item(tree, tabela, item_id, pop_up=pop)).pack(side="left",padx=10)

    elif tabela == "mangueiras":
        campos = ("Código","Max Pressão Trabalho","Min Pressão Ruptura","Diâmetro","Min Raio Curvatura","Gama Temperatura","Peso/Metro","Pressão Teste","Norma")
        dados_iniciais = (
            reg_data.get('codigo',''),
            reg_data.get('max_pressao_trabalho',''),
            reg_data.get('min_pressao_ruptura',''),
            reg_data.get('diametro',''),
            reg_data.get('min_raio_curvatura',''),
            reg_data.get('gama_temperatura',''),
            reg_data.get('peso_metro',''),
            reg_data.get('pressao_teste',''),
            reg_data.get('norma','')
        )

        for i,c in enumerate(campos):
            tb.Label(pop,text=c).grid(row=i,column=0,padx=6,pady=4,sticky="w")
            e = tb.Entry(pop,width=40)
            e.grid(row=i,column=1,padx=6,pady=4)
            e.insert(0,str(dados_iniciais[i]))
            entries_pop[c] = e

        # Campo Carta Gráfica (arquivo)
        carta_path_var = tk.StringVar(value=reg_data.get('carta_grafica_path',''))
        row_carta = len(campos)
        tb.Label(pop, text="Carta Gráfica").grid(row=row_carta, column=0, padx=6, pady=4, sticky="w")
        carta_frame = tb.Frame(pop)
        carta_frame.grid(row=row_carta, column=1, padx=6, pady=4, sticky="ew")
        carta_frame.grid_columnconfigure(0, weight=1)
        carta_entry = tb.Entry(carta_frame, width=30, textvariable=carta_path_var)
        carta_entry.grid(row=0, column=0, sticky="ew")
        def escolher_carta():
            path = filedialog.askopenfilename(title="Selecionar Carta Gráfica")
            if path:
                carta_path_var.set(path)
        tb.Button(carta_frame, text="Selecionar", command=escolher_carta).grid(row=0, column=1, padx=6)

        def salvar_pop():
            conn = get_conn()
            cur = conn.cursor()
            try:
                # Validação: Norma obrigatória
                if not entries_pop["Norma"].get().strip():
                    messagebox.showwarning("Aviso", "O campo 'Norma' é obrigatório.")
                    return
                dados_update = tuple(entries_pop[c].get() for c in campos) + (carta_path_var.get(), item_id)
                cur.execute("""UPDATE mangueiras SET codigo=?,max_pressao_trabalho=?,min_pressao_ruptura=?,diametro=?,min_raio_curvatura=?,gama_temperatura=?,peso_metro=?,pressao_teste=?, norma=?, carta_grafica_path=? WHERE id=?""",
                             dados_update)
                conn.commit()
                # Se houver arquivo selecionado, copiar para pasta organizada e atualizar caminho
                if carta_path_var.get():
                    try:
                        dest = salvar_carta_grafica(entries_pop["Código"].get(), carta_path_var.get())
                    except Exception:
                        dest = ""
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
        # Mangueiras: coloca os botões logo abaixo da linha de "Carta Gráfica"
        btn_frame_pop.grid(row=row_carta+1, column=0, columnspan=3, pady=(6,12), sticky="w")

        tb.Button(btn_frame_pop,text="💾 Salvar",bootstyle=SUCCESS,command=salvar_pop).pack(side="left",padx=10)
        tb.Button(btn_frame_pop,text="❌ Excluir",bootstyle=DANGER,
                      command=lambda: excluir_item(tree, tabela, item_id, pop_up=pop)).pack(side="left",padx=10)

    pop.protocol("WM_DELETE_WINDOW", lambda: (pop.grab_release(), pop.destroy()))
    pop.wait_window()

# ---------------- Montar interface (contém as treeviews e funções locais) ----------------
def montar_interface():
    global root
    criar_ou_atualizar_banco()
    # Garante tabela/meta e triggers para sincronização leve
    try:
        ensure_sync_meta_and_triggers()
    except Exception:
        pass

    # Usar Tk padrão e aplicar tema do ttkbootstrap para maior estabilidade em alguns ambientes
    root = tk.Tk()
    try:
        style = tb.Style()
        style.theme_use("superhero")
        # Minimiza as setas para um visual mais enxuto, mantendo o tema original
        style.configure("Vertical.TScrollbar", arrowsize=10)
        style.configure("Horizontal.TScrollbar", arrowsize=10)
    except Exception:
        # Fallback silencioso caso o tema não esteja disponível
        pass
    root.title("Sistema Mangueiras PTS - HP")
    root.geometry("1400x900")

    tabControl = tb.Notebook(root)
    tabControl.pack(expand=1,fill="both")

    # ---------------- Variáveis e Funções de Callback (Definidas dentro de montar_interface) ----------------

    tree_pts, tree_clientes, tree_mang = None, None, None
    entries = {}
    filters = {}
    imprimir_var = tb.BooleanVar(value=False)
    # Opções de geração de documentos por PTS
    gerar_certificado_var = tb.BooleanVar(value=True)
    gerar_qr_var = tb.BooleanVar(value=True)
    gerar_etiqueta_var = tb.BooleanVar(value=True)
    pts_cert_combo = None
    pts_qr_combo = None
    # Referência para janela de visualização completa
    fullview_win = None

    # Funções de Atualização das Treeviews
    def carregar_treeview():
        nonlocal tree_pts, filters
        if not tree_pts: return
        for row in tree_pts.get_children(): tree_pts.delete(row)
        conn = get_conn()
        cur = conn.cursor()
        query = "SELECT id,data_iso,mangueira_tipo,terminal_1,terminal_2,comprimento_mm,cliente,po,nf,pts,cod_mang_montada FROM registros"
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

    # Abre uma nova janela maximizada com toda a tabela PTS, sem scroll horizontal
    def abrir_janela_fullview():
        nonlocal fullview_win
        # Se já existe e está viva, apenas traz para frente
        if fullview_win and fullview_win.winfo_exists():
            try:
                fullview_win.deiconify(); fullview_win.focus_force()
            except Exception:
                pass
            return

        win = tk.Toplevel(root)
        win.title("Visualização completa - PTS")
        try:
            win.state('zoomed')  # maximiza no Windows
        except Exception:
            win.geometry("1600x900")
        fullview_win = win
        def fechar_fullview():
            try:
                unregister_sync_callback('fullview_pts')
            except Exception:
                pass
            try:
                setattr_nonlocal('fullview_win', None)
            except Exception:
                pass
            try:
                win.destroy()
            except Exception:
                pass
        win.protocol("WM_DELETE_WINDOW", fechar_fullview)

        # Cabeçalho simples
        header = tb.Frame(win)
        header.pack(fill="x", padx=10, pady=8)
        tb.Label(header, text="Exibindo todos os registros PTS", bootstyle=INFO).pack(side="left")
        # Controles de ação à direita
        tb.Button(header, text="Exportar Selecionados", bootstyle=SUCCESS, command=lambda: exportar_fullview_excel_selecionados()).pack(side="right")
        tb.Button(header, text="Exportar Excel", bootstyle=PRIMARY, command=lambda: exportar_fullview_excel()).pack(side="right", padx=(6, 0))
        # Ordenação multi-coluna
        multi_sort_var = tk.BooleanVar(value=False)
        tb.Checkbutton(header, text="🔀 Multi-ord.", variable=multi_sort_var).pack(side="right", padx=(6,0))
        limpar_ord_btn = tb.Button(header, text="🔁 Limpar ord.")
        limpar_ord_btn.pack(side="right", padx=(6,0))
        tb.Button(header, text="Fechar", bootstyle=DANGER, command=fechar_fullview).pack(side="right")

        # Painel de filtros específico da janela completa
        filtros_frame = tb.LabelFrame(win, text="🔎 Filtros (janela completa)", padding=10)
        filtros_frame.pack(fill="x", padx=10, pady=(0, 8))
        flt_inner = tb.Frame(filtros_frame)
        flt_inner.pack(fill="x")

        flt_entries = {}
        keys = [("Cliente", "cliente"), ("PO", "po"), ("NF", "nf"), ("PTS", "pts")]
        for i, (lab, key) in enumerate(keys):
            tb.Label(flt_inner, text=lab).grid(row=0, column=i*2, padx=4, pady=2, sticky='e')
            e = tb.Entry(flt_inner, width=20)
            e.grid(row=0, column=i*2+1, padx=(4, 10), pady=2, sticky='w')
            flt_entries[key] = e

        # Área principal com Treeview e apenas scrollbar vertical
        main = tb.Frame(win)
        main.pack(fill="both", expand=True, padx=10, pady=(0,10))
        main.columnconfigure(0, weight=1)
        main.rowconfigure(0, weight=1)

        # Usa as mesmas colunas da aba PTS, com estilo de tabela
        tv = tb.Treeview(main, columns=cols_pts, show='headings', selectmode='extended', bootstyle='info-table')
        # Estado de ordenação
        sort_state = {col: False for col in cols_pts}  # False = asc, True = desc
        sort_keys = []  # [(col, reverse)] onde primeiro é a chave primária
        header_texts = {col: col for col in cols_pts}
        def _sort_key(v):
            # Garante tipos comparáveis: primeiro números, depois texto
            if v is None:
                return (1, 0.0, "")
            s = str(v).strip()
            # tenta int
            if s.isdigit():
                return (0, float(int(s)), "")
            # tenta float
            try:
                f = float(s.replace(',', '.'))
                return (0, f, "")
            except Exception:
                pass
            return (1, 0.0, s.lower())
        def _apply_sort_pairs(pairs):
            # Aplica ordenação estável da menor prioridade para a maior
            for col_key, reverse in reversed(sort_keys):
                try:
                    idx = cols_pts.index(col_key)
                except ValueError:
                    continue
                pairs.sort(key=lambda p: _sort_key(p[1][idx]), reverse=reverse)
            return pairs

        def sort_by_column(col):
            try:
                idx = cols_pts.index(col)
            except ValueError:
                return
            items = list(tv.get_children(''))
            rows = [tv.item(i)['values'] for i in items]
            # Emparelha item com valor alvo
            pairs = list(zip(items, rows))
            if multi_sort_var.get():
                # Se já existe, alterna direção e torna primário
                found_index = None
                for i, (c, rev) in enumerate(sort_keys):
                    if c == col:
                        found_index = i
                        new_rev = not rev
                        sort_keys.pop(i)
                        sort_keys.insert(0, (col, new_rev))
                        sort_state[col] = new_rev
                        break
                if found_index is None:
                    sort_keys.insert(0, (col, False))
                    sort_state[col] = False
            else:
                new_rev = not sort_state[col]
                sort_state[col] = new_rev
                sort_keys.clear()
                sort_keys.append((col, new_rev))

            pairs = _apply_sort_pairs(pairs)
            for i, (item_id, _) in enumerate(pairs):
                tv.move(item_id, '', i)
            # Atualiza textos dos cabeçalhos com seta visual
            for c in cols_pts:
                tv.heading(c, text=header_texts[c])
            for c, rev in sort_keys:
                tv.heading(c, text=f"{header_texts[c]} {'▼' if rev else '▲'}")
        for col in cols_pts:
            tv.heading(col, text=col, command=lambda c=col: sort_by_column(c))
            tv.column(col, anchor='w', stretch=True, width=150)

        # Duplo clique para editar item como na aba principal
        tv.bind("<Double-1>", lambda event: editar_item(tv, "registros", event))

        vsb = tb.Scrollbar(main, orient='vertical', command=tv.yview)
        tv.configure(yscrollcommand=vsb.set)
        tv.grid(row=0, column=0, sticky='nsew')
        # Posiciona scrollbar vertical fina
        try:
            sbar_thick = SBAR_THICK
        except Exception:
            sbar_thick = 10
        vsb.place(relx=1.0, x=-sbar_thick, rely=0.0, relheight=1.0, width=sbar_thick)

        # Barra de status com total de registros
        status_frame = tb.Frame(win)
        status_frame.pack(fill='x', padx=10, pady=(4, 10))
        status_lbl = tb.Label(status_frame, text="", bootstyle=SECONDARY)
        status_lbl.pack(side='left')

        def status_flash():
            try:
                status_lbl.configure(bootstyle=SUCCESS)
                win.after(800, lambda: status_lbl.configure(bootstyle=SECONDARY))
            except Exception:
                pass

        # Ajusta a largura das colunas para caber no espaço disponível (sem scroll horizontal)
        def ajustar_larguras(event=None):
            try:
                total_w = tv.winfo_width() - sbar_thick
                if total_w <= 0:
                    return
                n = len(cols_pts)
                base = max(80, int(total_w / n))
                # Distribui igualmente; colunas de texto mais longo ganham bônus simples
                bonuses = {
                    "Cliente": 40,
                    "Mangueira": 40,
                    "PO": 20,
                    "NF": 20,
                }
                # Soma dos bônus para não estourar a largura
                total_bonus = sum(bonuses.get(col, 0) for col in cols_pts)
                extra_per_col = 0
                if total_bonus > 0:
                    extra_per_col = int(min(120, total_w * 0.15) / max(1, total_bonus))
                used = 0
                for i, col in enumerate(cols_pts):
                    w = base + bonuses.get(col, 0) * extra_per_col
                    # Última coluna recebe restante para fechar o total
                    if i == n-1:
                        w = max(80, total_w - used)
                    tv.column(col, width=w)
                    used += w
            except Exception:
                pass

        tv.bind('<Configure>', ajustar_larguras)

        # Constrói WHERE a partir dos filtros locais
        def build_where():
            filtros = []
            params = []
            for key, e in flt_entries.items():
                v = e.get().strip()
                if v:
                    filtros.append(f"{key} LIKE ?")
                    params.append(f"%{v}%")
            where = (" WHERE " + " AND ".join(filtros)) if filtros else ""
            return where, params

        # Carrega dados com aplicação de filtros
        last_rows = []
        def load_fullview_data():
            for row in tv.get_children():
                tv.delete(row)
            conn = get_conn(); cur = conn.cursor()
            where, params = build_where()
            sql = (
                "SELECT id,data_iso,mangueira_tipo,terminal_1,terminal_2,comprimento_mm,cliente,po,nf,pts,cod_mang_montada "
                "FROM registros" + where + " ORDER BY id DESC"
            )
            cur.execute(sql, params)
            rows = cur.fetchall(); conn.close()
            last_rows[:] = rows

            # Inserção em lotes para responsividade
            batch = 500
            for i in range(0, len(rows), batch):
                chunk = rows[i:i+batch]
                for r in chunk:
                    tv.insert('', 'end', values=r)
                tv.update_idletasks()

            try:
                ts = datetime.now().strftime('%H:%M:%S')
            except Exception:
                ts = ''
            status_lbl.config(text=f"{len(rows)} registros encontrados • Atualizado {ts}")
            ajustar_larguras()
            status_flash()

        def limpar_ordenacao():
            sort_keys.clear()
            for c in cols_pts:
                tv.heading(c, text=header_texts[c])
        limpar_ord_btn.configure(command=limpar_ordenacao)

        # Exportar Excel com filtros atuais
        def exportar_fullview_excel():
            try:
                path = filedialog.asksaveasfilename(
                    title="Salvar como",
                    defaultextension=".xlsx",
                    filetypes=[("Excel", ".xlsx"), ("Todos", ".*")],
                    initialfile="PTS_fullview.xlsx",
                )
                if not path:
                    return
                # Garante dados atualizados conforme filtros
                where, params = build_where()
                conn = get_conn(); cur = conn.cursor()
                sql = (
                    "SELECT id,data_iso,mangueira_tipo,terminal_1,terminal_2,comprimento_mm,cliente,po,nf,pts,cod_mang_montada "
                    "FROM registros" + where + " ORDER BY id DESC"
                )
                cur.execute(sql, params)
                rows = cur.fetchall(); conn.close()
                try:
                    df = pd.DataFrame(rows, columns=cols_pts)
                    df.to_excel(path, index=False)
                    messagebox.showinfo("Exportação", f"Arquivo Excel exportado com sucesso:\n{path}")
                except Exception as e:
                    messagebox.showerror("Exportação", f"Falha ao exportar Excel: {e}")
            except Exception as e:
                messagebox.showerror("Exportação", f"Erro: {e}")

        # Exportar apenas selecionados
        def exportar_fullview_excel_selecionados():
            try:
                sel = tv.selection()
                if not sel:
                    messagebox.showinfo("Exportação", "Selecione ao menos um registro na tabela.")
                    return
                path = filedialog.asksaveasfilename(
                    title="Salvar selecionados como",
                    defaultextension=".xlsx",
                    filetypes=[("Excel", ".xlsx"), ("Todos", ".*")],
                    initialfile="PTS_selecionados.xlsx",
                )
                if not path:
                    return
                rows = [tv.item(i)["values"] for i in sel]
                try:
                    df = pd.DataFrame(rows, columns=cols_pts)
                    df.to_excel(path, index=False)
                    messagebox.showinfo("Exportação", f"Selecionados exportados com sucesso:\n{path}")
                except Exception as e:
                    messagebox.showerror("Exportação", f"Falha ao exportar Excel: {e}")
            except Exception as e:
                messagebox.showerror("Exportação", f"Erro: {e}")

        # Botões de buscar e limpar
        tb.Button(flt_inner, text="Buscar", bootstyle=INFO, command=load_fullview_data).grid(row=0, column=len(keys)*2, padx=6)
        def limpar_e_buscar():
            for e in flt_entries.values():
                try:
                    e.delete(0, 'end')
                except Exception:
                    pass
            load_fullview_data()
        tb.Button(flt_inner, text="Limpar", bootstyle=SECONDARY, command=limpar_e_buscar).grid(row=0, column=len(keys)*2+1, padx=6)

        # Carregamento inicial
        load_fullview_data()
        # Registrar para sincronização com preservação de scroll
        try:
            register_sync_callback(
                'fullview_pts',
                load_fullview_data,
                get_yview=lambda: tv.yview()[0],
                set_yview=lambda y: tv.yview_moveto(y)
            )
        except Exception:
            pass

    # Helper para protocol WM_DELETE_WINDOW em closure
    def setattr_nonlocal(name, value):
        nonlocal fullview_win
        if name == 'fullview_win':
            fullview_win = value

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
        # Seleciona apenas as colunas exibidas na treeview para evitar mismatch
        cur.execute(
            """
            SELECT id, codigo, max_pressao_trabalho, min_pressao_ruptura, diametro,
                   min_raio_curvatura, gama_temperatura, peso_metro, pressao_teste, norma, carta_grafica_path
            FROM mangueiras ORDER BY codigo ASC
            """
        )
        for r in cur.fetchall():
            tree_mang.insert("", "end", values=r)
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
        # Tentar caminho organizado com base em cliente/po do PTS
        path = None
        try:
            conn = get_conn(); cur = conn.cursor()
            cur.execute("SELECT cliente, po FROM registros WHERE pts = ?", (pts,))
            row = cur.fetchone(); conn.close()
            if row:
                cliente, po = row
                paths = criar_estrutura_pastas(cliente, po, pts)
                filename = f"{pts}_certificado.{ 'docx' if tipo=='word' else 'pdf' }"
                path = os.path.join(paths['certificados'], filename)
        except Exception:
            pass
        if not path or not os.path.exists(path):
            # Fallback raiz
            path = os.path.join(CERT_DIR, f"{pts}_certificado.{ 'docx' if tipo=='word' else 'pdf' }")
        if os.path.exists(path):
            try:
                os.startfile(path)
            except Exception as e:
                messagebox.showerror("Erro", f"Não foi possível abrir o arquivo: {e}")
        else:
            messagebox.showwarning("Aviso","Certificado não encontrado! Verifique se ele foi gerado.")

    def abrir_qr(pts):
        if not pts: return
        path = None
        try:
            conn = get_conn(); cur = conn.cursor()
            cur.execute("SELECT cliente, po FROM registros WHERE pts = ?", (pts,))
            row = cur.fetchone(); conn.close()
            if row:
                cliente, po = row
                paths = criar_estrutura_pastas(cliente, po, pts)
                path = os.path.join(paths['qr_codes'], f"{pts}.png")
        except Exception:
            pass
        if not path or not os.path.exists(path):
            path = os.path.join(QR_DIR, f"{pts}.png")
        if os.path.exists(path):
            try:
                os.startfile(path)
            except Exception as e:
                messagebox.showerror("Erro", f"Não foi possível abrir o arquivo: {e}")
        else:
            messagebox.showwarning("Aviso","QR code não encontrado!")

    def abrir_etiqueta(pts):
        if not pts: return
        path = None
        try:
            conn = get_conn(); cur = conn.cursor()
            cur.execute("SELECT cliente, po FROM registros WHERE pts = ?", (pts,))
            row = cur.fetchone(); conn.close()
            if row:
                cliente, po = row
                paths = criar_estrutura_pastas(cliente, po, pts)
                path = os.path.join(paths['etiquetas'], f"{pts}_etiqueta.pdf")
        except Exception:
            pass
        if not path or not os.path.exists(path):
            path = os.path.join(ETIQUETA_DIR, f"{pts}_etiqueta.pdf")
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
        # Seleção de impressora
        frame_p = tb.Frame(pop_print)
        frame_p.pack(pady=(4,2), fill='x')
        tb.Label(frame_p, text="Impressora:").grid(row=0, column=0, padx=6)
        try:
            import win32print
            printers_list = [p[2] for p in win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS)]
        except Exception:
            printers_list = []
        # escolha padrão
        default_choices = ["ELGINL-42", "ELGIN L-42", "ByLabel", "BYLABEL", "Operacional"]
        default_prn = next((p for p in default_choices if p in printers_list), PRINTER_NAME)
        printer_var = tb.StringVar(value=default_prn)
        cb_prn = tb.Combobox(frame_p, values=printers_list or [default_prn], textvariable=printer_var, state="readonly")
        cb_prn.grid(row=0, column=1, padx=6, sticky='ew')
        frame_p.grid_columnconfigure(1, weight=1)

        # Seleção de arquivo .BYL (opcional)
        frame_b = tb.Frame(pop_print)
        frame_b.pack(pady=(2,4), fill='x')
        tb.Label(frame_b, text="Arquivo .BYL:").grid(row=0, column=0, padx=6)
        # Prefere um layout padrão, se existir
        default_byl = BYLABEL_DEFAULT_BYL if os.path.isfile(BYLABEL_DEFAULT_BYL) else ""
        byl_var = tb.StringVar(value=default_byl)
        ent_byl = tb.Entry(frame_b, textvariable=byl_var)
        ent_byl.grid(row=0, column=1, padx=6, sticky='ew')
        def pick_byl():
            path = filedialog.askopenfilename(title="Selecione arquivo .BYL", filetypes=[("BYLabel", "*.byl"), ("Todos", "*.*")])
            if path:
                byl_var.set(path)
        tb.Button(frame_b, text="Selecionar", command=pick_byl, bootstyle=SECONDARY).grid(row=0, column=2, padx=6)
        frame_b.grid_columnconfigure(1, weight=1)

        # Quantidade de cópias
        frame_q = tb.Frame(pop_print)
        frame_q.pack(pady=4)
        tb.Label(frame_q, text="Quantidade de cópias:").grid(row=0, column=0, padx=6)
        qtd_var = tb.IntVar(value=1)
        sb = tb.Spinbox(frame_q, from_=1, to=100, textvariable=qtd_var, width=6)
        sb.grid(row=0, column=1, padx=6)

        def do_print():
            try:
                gerar_qrcode(reg['pts'])
                etiqueta = gerar_etiqueta_pdf(reg)
                copies = int(qtd_var.get())
                try:
                    # Se um .BYL foi fornecido, tenta imprimir pelo ByLabel; caso contrário, imprime PDF
                    byl_path = byl_var.get().strip()
                    if byl_path and os.path.isfile(byl_path):
                        imprimir_bylabel(byl_path, printer_name=printer_var.get(), copies=copies)
                    else:
                        imprimir_pdf_printer(etiqueta, printer_name=printer_var.get(), copies=copies)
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
        nonlocal entries, imprimir_var, gerar_certificado_var, gerar_qr_var, gerar_etiqueta_var

        try:
            comprimento = entries['comprimento_mm'].get().strip()
            if not comprimento:
                raise ValueError("O campo 'Comprimento mm' é obrigatório.")
            int(comprimento)

            campos_obrigatorios = ['mangueira_tipo', 'cliente']
            for k in campos_obrigatorios:
                if not entries[k].get().strip():
                    raise ValueError(f"O campo '{k.replace('_', ' ').capitalize()}' é obrigatório.")

            # Quantidade de registros para criar em lote
            qtd_var = entries.get('qtd_registros_var')
            qtd = int(qtd_var.get()) if qtd_var else 1
            if qtd < 1: qtd = 1
            pts_list = []
            for i in range(qtd):
                pts = salvar_registro(
                    mangueira_tipo=entries['mangueira_tipo'].get().strip(),
                    terminal_1=entries['terminal_1'].get().strip(),
                    terminal_2=entries['terminal_2'].get().strip(),
                    comprimento_mm=comprimento,
                    norma="",
                    cliente=entries['cliente'].get().strip(),
                    po=entries['po'].get().strip(),
                    nf=entries['nf'].get().strip(),
                    cod_mang_montada=entries['cod_mang_montada'].get().strip(),
                    responsavel_teste=entries['responsavel_teste'].get().strip(),
                    data_teste=entries['data_teste'].get().strip(),
                    gerar_certificado=bool(gerar_certificado_var.get()),
                    gerar_qr=bool(gerar_qr_var.get()),
                    gerar_etiqueta=bool(gerar_etiqueta_var.get()),
                    imprimir=imprimir_var.get()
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
    # Responsividade: coluna de entrada expande horizontalmente
    frame_cadastro.columnconfigure(0, weight=0)
    frame_cadastro.columnconfigure(1, weight=1)

    labels = [
        ("Tipo da Mangueira","mangueira_tipo", get_mangueiras()),
        ("Terminal 1","terminal_1", None),
        ("Terminal 2","terminal_2", None),
        ("Comprimento mm","comprimento_mm", None),
        ("Cliente","cliente", get_clientes()),
        ("PO","po", None),
        ("NF","nf", None),
        ("Cód. Mang Montada","cod_mang_montada", None),
        ("Responsável Teste","responsavel_teste", None),
        ("Data Teste","data_teste", None)
    ]

    # Espaçamentos padronizados
    LABEL_PADX = 10
    ENTRY_PADX = 10
    FIELD_PADY = 6

    for i,(lab,key, values) in enumerate(labels):
        tb.Label(frame_cadastro, text=lab, bootstyle=PRIMARY).grid(
            row=i, column=0, sticky="e", padx=(LABEL_PADX, 6), pady=(FIELD_PADY, FIELD_PADY)
        )
        if values is not None:
            e = tb.Combobox(frame_cadastro, values=values)
        else:
            e = tb.Entry(frame_cadastro)
        e.grid(row=i, column=1, padx=(6, ENTRY_PADX), pady=(FIELD_PADY, FIELD_PADY), sticky="ew")
        entries[key] = e

    # Spinbox para quantidade de registros em lote
    tb.Label(frame_cadastro, text="Qtd registros (lote)").grid(row=len(labels), column=0, sticky="e", padx=(LABEL_PADX, 6), pady=(FIELD_PADY, FIELD_PADY))
    qtd_var = tb.IntVar(value=1)
    sb_qtd = tb.Spinbox(frame_cadastro, from_=1, to=200, textvariable=qtd_var, width=8)
    sb_qtd.grid(row=len(labels), column=1, sticky="w", padx=(6, ENTRY_PADX), pady=(FIELD_PADY, FIELD_PADY))
    # Guarda a var no dicionário para uso posterior
    entries['qtd_registros_var'] = qtd_var

    # Separador visual entre campos e opções
    tb.Separator(frame_cadastro, bootstyle=PRIMARY).grid(row=len(labels)+1, column=0, columnspan=2, sticky="ew", pady=(10, 6))

    check_frame = tb.Frame(frame_cadastro)
    check_frame.grid(row=len(labels)+2, column=0, columnspan=2, pady=(6, 6), sticky="w")
    # Opções de geração: usuário escolhe qualquer combinação
    tb.Checkbutton(check_frame, text="Gerar Certificado", bootstyle="success", variable=gerar_certificado_var).pack(side="left", padx=6)
    tb.Checkbutton(check_frame, text="Gerar QR Code", bootstyle="success", variable=gerar_qr_var).pack(side="left", padx=6)
    tb.Checkbutton(check_frame, text="Gerar Etiqueta", bootstyle="success", variable=gerar_etiqueta_var).pack(side="left", padx=6)
    # Opção de impressão direta das etiquetas geradas
    tb.Checkbutton(check_frame, text="Imprimir etiqueta direto", bootstyle="warning", variable=imprimir_var).pack(side="left", padx=12)

    tb.Button(frame_cadastro,text="🚀 Gerar & Salvar Registro(s)",bootstyle=SUCCESS,
              command=gerar_click).grid(row=len(labels)+3,column=0,columnspan=2,pady=10, sticky="ew")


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

    # Toggle de visualização completa (ativa carregamento de todos os registros com scroll infinito)
    show_all_var = tk.BooleanVar(value=False)
    tb.Checkbutton(filter_frame_inner, text="Exibir tudo (visualização completa)", variable=show_all_var, bootstyle="info", command=lambda: on_toggle_show_all()).grid(row=1, column=0, columnspan=4, sticky="w", padx=4, pady=(8, 0))


    # B. Frame da Treeview (Linha 1)
    frame_tree = tb.Frame(frame_principal_tabela)
    frame_tree.grid(row=1, column=0, sticky="nsew", pady=(0, 4))

    # Contêiner alternativo para modo cards em telas estreitas
    frame_cards = tb.Frame(frame_principal_tabela)
    # Oculto por padrão; será mostrado quando a largura for pequena
    frame_cards.grid(row=1, column=0, sticky="nsew", pady=(0, 4))
    frame_cards.grid_remove()
    cards_canvas = tk.Canvas(frame_cards, highlightthickness=0)
    # Scrollbar com checagem de carga adicional
    def _on_cards_scroll(*args):
        cards_canvas.yview(*args)
        _check_load_more_cards()
    cards_vsb = tb.Scrollbar(frame_cards, orient="vertical", command=_on_cards_scroll)
    cards_canvas.configure(yscrollcommand=cards_vsb.set)
    cards_canvas.pack(side="left", fill="both", expand=True)
    cards_vsb.place(relx=1.0, x=-10, rely=0.0, relheight=1.0, width=10)
    cards_inner = tb.Frame(cards_canvas)
    cards_window = cards_canvas.create_window((0,0), window=cards_inner, anchor="nw")
    def _cards_configure(event=None):
        cards_canvas.configure(scrollregion=cards_canvas.bbox("all"))
        cards_canvas.itemconfigure(cards_window, width=cards_canvas.winfo_width())
    cards_inner.bind("<Configure>", _cards_configure)
    # Mouse wheel no modo cards
    def _on_cards_mousewheel(event):
        try:
            cards_canvas.yview_scroll(-1 if event.delta > 0 else 1, "units")
            _check_load_more_cards()
        except Exception:
            pass
    cards_canvas.bind("<MouseWheel>", _on_cards_mousewheel)
    # Tornar a área interna responsiva para grid
    frame_tree.rowconfigure(0, weight=1)
    frame_tree.columnconfigure(0, weight=1)
    # Reservar colunas para barras e indicador
    frame_tree.columnconfigure(1, weight=0)
    frame_tree.columnconfigure(2, weight=0)

    cols_pts = ("ID","Data","Mangueira","Terminal 1","Terminal 2","Comprimento mm","Cliente","PO","NF","PTS","Cód Mang Montada")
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

    # Treeview principal com grid
    tree_pts.grid(row=0, column=0, sticky="nsew")

    # Espessura fina e proporcional das barras
    SBAR_THICK = 10  # ~40% mais fino que o padrão

    # Scroll infinito: estado e funções auxiliares
    pts_page_size = 200
    pts_offset = 0
    pts_total = 0
    pts_loading = False

    def _build_filters_where():
        where_sql = ""
        params = []
        filtros = []
        for k,e in filters.items():
            v = e.get().strip()
            if v:
                filtros.append(f"{k} LIKE ?")
                params.append(f"%{v}%")
        if filtros:
            where_sql = " WHERE " + " AND ".join(filtros)
        return where_sql, params

    def _count_total():
        conn = get_conn(); cur = conn.cursor()
        where_sql, params = _build_filters_where()
        cur.execute(f"SELECT COUNT(*) FROM registros{where_sql}", params)
        total = cur.fetchone()[0]
        conn.close()
        return total

    def _load_next_page(to_cards=False):
        nonlocal pts_offset, pts_total, pts_loading
        if pts_loading: return
        if pts_offset >= pts_total: return
        pts_loading = True
        conn = get_conn(); cur = conn.cursor()
        where_sql, params = _build_filters_where()
        query = ("SELECT id,data_iso,mangueira_tipo,terminal_1,terminal_2,comprimento_mm,cliente,po,nf,pts,cod_mang_montada "
                 "FROM registros" + where_sql + " ORDER BY id DESC LIMIT ? OFFSET ?")
        cur.execute(query, (*params, pts_page_size, pts_offset))
        rows = cur.fetchall()
        conn.close()
        if to_cards:
            _append_cards(rows)
        else:
            for r in rows:
                tree_pts.insert("", "end", values=r)
        pts_offset += len(rows)
        pts_loading = False

    def _append_cards(rows):
        # Cria cartões simples com informações principais
        for r in rows:
            card = tb.Frame(cards_inner, padding=8, bootstyle="info")
            card.pack(fill="x", expand=True, padx=8, pady=6)
            # Campos principais: PTS, Cliente, PO, NF, Data
            _id, data_iso, mangueira_tipo, t1, t2, comp_mm, cliente, po, nf, pts, cod_mang = r
            tb.Label(card, text=f"PTS: {pts}", bootstyle=PRIMARY).pack(anchor="w")
            tb.Label(card, text=f"Cliente: {cliente} | PO: {po} | NF: {nf}").pack(anchor="w")
            tb.Label(card, text=f"Data: {data_iso} | Mangueira: {mangueira_tipo}").pack(anchor="w")
            tb.Label(card, text=f"Terminais: {t1} / {t2} | Comp(mm): {comp_mm}").pack(anchor="w")

    def _reset_fullview(to_cards=False):
        nonlocal pts_offset, pts_total
        # Limpa conteúdo atual
        for row in tree_pts.get_children(): tree_pts.delete(row)
        for child in cards_inner.winfo_children(): child.destroy()
        pts_offset = 0
        pts_total = _count_total()
        _load_next_page(to_cards=to_cards)

    def _check_load_more():
        try:
            first, last = tree_pts.yview()
        except Exception:
            return
        if show_all_var.get() and not pts_loading and pts_offset < pts_total and last > 0.95:
            _load_next_page(to_cards=_is_cards_mode())

    def _check_load_more_cards():
        try:
            first, last = cards_canvas.yview()
        except Exception:
            return
        if show_all_var.get() and not pts_loading and pts_offset < pts_total and last > 0.95:
            _load_next_page(to_cards=True)

    def on_toggle_show_all():
        # Ao acionar, abre uma nova janela dedicada sem scroll horizontal
        if show_all_var.get():
            abrir_janela_fullview()
            # Volta o toggle para desligado para evitar confusão visual
            try:
                show_all_var.set(False)
            except Exception:
                pass

    # Scrollbar vertical com checagem de carregamento
    def _on_scroll_v(*args):
        tree_pts.yview(*args)
        _check_load_more()
    sb_pts_v = tb.Scrollbar(
        frame_tree,
        orient="vertical",
        command=_on_scroll_v,
    )
    sb_pts_v.place(relx=1.0, x=-SBAR_THICK, rely=0.0, relheight=1.0, width=SBAR_THICK)
    tree_pts.configure(yscrollcommand=sb_pts_v.set)

    # Scrollbar horizontal (aparece quando necessário)
    sb_pts_h = tb.Scrollbar(
        frame_tree,
        orient="horizontal",
        command=tree_pts.xview,
    )
    # Usa placement responsivo para controlar espessura
    sb_pts_h.place(rely=1.0, y=-SBAR_THICK, relx=0.0, relwidth=1.0, height=SBAR_THICK)
    tree_pts.configure(xscrollcommand=sb_pts_h.set)

    # Bindings de rolagem com comportamento padrão (sem inércia)
    def _on_mousewheel(event):
        try:
            tree_pts.yview_scroll(-1 if event.delta > 0 else 1, "units")
        except Exception:
            pass

    def _on_shift_mousewheel(event):
        try:
            tree_pts.xview_scroll(-1 if event.delta > 0 else 1, "units")
        except Exception:
            pass

    tree_pts.bind("<MouseWheel>", _on_mousewheel)
    tree_pts.bind("<Shift-MouseWheel>", _on_shift_mousewheel)
    tree_pts.bind("<Configure>", lambda e: _check_load_more())

    # Alterna entre Treeview e Cards de acordo com largura
    def _is_cards_mode():
        return frame_principal_tabela.winfo_width() < 850 and show_all_var.get()

    def _apply_view_mode():
        if _is_cards_mode():
            frame_tree.grid_remove()
            frame_cards.grid()
            _reset_fullview(to_cards=True)
        else:
            frame_cards.grid_remove()
            frame_tree.grid()
            if show_all_var.get():
                _reset_fullview(to_cards=False)
            else:
                carregar_treeview()

    frame_principal_tabela.bind("<Configure>", lambda e: _apply_view_mode())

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
    # Espessura fina com placement responsivo
    try:
        sb_cli.place(relx=1.0, x=-SBAR_THICK, rely=0.0, relheight=1.0, width=SBAR_THICK)
    except Exception:
        # caso SBAR_THICK não esteja no escopo por algum motivo, usa fallback visual
        sb_cli.place(relx=1.0, x=-10, rely=0.0, relheight=1.0, width=10)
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

    campos_mang = ["Código","Max Pressão Trabalho","Min Pressão Ruptura","Diâmetro","Min Raio Curvatura","Gama Temperatura","Peso/Metro","Pressão Teste","Norma"]
    entries_mang = {}

    for i,c in enumerate(campos_mang):
        tb.Label(frame_mang,text=c).grid(row=i,column=0,padx=6,pady=4,sticky="w")
        e = tb.Entry(frame_mang,width=50)
        e.grid(row=i,column=1,padx=6,pady=4,sticky="w")
        entries_mang[c] = e

    # Campo para Carta Gráfica
    tb.Label(frame_mang, text="Carta Gráfica").grid(row=len(campos_mang), column=0, padx=6, pady=4, sticky="w")
    carta_mang_var = tk.StringVar()
    carta_mang_entry = tb.Entry(frame_mang, textvariable=carta_mang_var, width=50, state="readonly")
    carta_mang_entry.grid(row=len(campos_mang), column=1, padx=6, pady=4, sticky="w")

    def selecionar_carta_mangueira():
        filename = filedialog.askopenfilename(
            title="Selecionar Carta Gráfica",
            filetypes=[
                ("Documentos", "*.pdf;*.doc;*.docx"),
                ("Imagens", "*.png;*.jpg;*.jpeg"),
                ("Todos os arquivos", "*.*"),
            ]
        )
        if filename:
            carta_mang_var.set(filename)

    tb.Button(frame_mang, text="📁 Selecionar", bootstyle=INFO, command=selecionar_carta_mangueira).grid(row=len(campos_mang), column=2, padx=6, pady=4)

    def salvar_mangueira_click():
        # Validação: campo Norma obrigatório
        norma_val = entries_mang.get("Norma").get().strip()
        if not norma_val:
            messagebox.showwarning("Aviso", "O campo 'Norma' é obrigatório para cadastrar mangueiras.")
            return
        salvar_mangueira(
            [entries_mang[c].get() for c in campos_mang],
            carregar_treeview_mangueiras,
            carta_mang_var.get() or None,
        )

    tb.Button(
        frame_mang,
        text="Salvar Mangueira",
        bootstyle=SUCCESS,
        command=salvar_mangueira_click,
    ).grid(row=len(campos_mang)+1, column=0, columnspan=3, pady=8, sticky="ew")

    # Barra de ações da aba Mangueiras posicionada ACIMA da tabela
    btn_bar_mang_top = tb.Frame(tab_mang)
    btn_bar_mang_top.pack(pady=4, fill="x")
    tb.Button(btn_bar_mang_top, text="Editar Mangueira (Selecionado)", bootstyle=PRIMARY,
              command=lambda: editar_item(tree_mang, "mangueiras")).pack(side="left", padx=6)

    # Ponte que será ligada à função real após a definição
    abrir_carta_cmd = lambda: messagebox.showerror("Abrir Carta Gráfica", "Função ainda não carregada.")
    tb.Button(btn_bar_mang_top, text="Abrir Carta Gráfica", bootstyle=INFO,
              command=lambda: abrir_carta_cmd()).pack(side="left", padx=6)
    tb.Button(btn_bar_mang_top, text="🔁 Atualizar", bootstyle=SECONDARY,
              command=carregar_treeview_mangueiras).pack(side="left", padx=6)
    tb.Button(btn_bar_mang_top, text="📥 Exportar Excel (Banco Todo)", bootstyle=INFO,
              command=lambda: exportar_tabela_excel("mangueiras")).pack(side="left", padx=6)
    tb.Button(btn_bar_mang_top, text="📤 Exportar Selecionados", bootstyle=INFO,
              command=lambda: exportar_selecionados_excel(tree_mang, "mangueiras")).pack(side="left", padx=6)

    frame_tree_mang = tb.Frame(tab_mang)
    frame_tree_mang.pack(fill="both",expand=True,padx=12,pady=(6,2))

    cols_mang = ("ID",)+tuple(campos_mang)+("Carta Gráfica",)
    tree_mang = tb.Treeview(frame_tree_mang,columns=cols_mang,show="headings",bootstyle="info-table", selectmode="extended")
    for col in cols_mang:
        tree_mang.heading(col,text=col)
        tree_mang.column(col,anchor="w",width=120)

    tree_mang.pack(fill="both",expand=True,side="left")

    sb_mang = tb.Scrollbar(frame_tree_mang,orient="vertical",command=tree_mang.yview)
    # Espessura fina com placement responsivo
    try:
        sb_mang.place(relx=1.0, x=-SBAR_THICK, rely=0.0, relheight=1.0, width=SBAR_THICK)
    except Exception:
        sb_mang.place(relx=1.0, x=-10, rely=0.0, relheight=1.0, width=10)
    tree_mang.configure(yscrollcommand=sb_mang.set)

    tree_mang.bind("<Double-1>", lambda event: editar_item(tree_mang, "mangueiras", event))

    def abrir_carta_grafica_mangueira_selecionada():
        sel = tree_mang.selection()
        if not sel:
            messagebox.showwarning("Abrir Carta Gráfica", "Selecione uma mangueira na lista.")
            return
        try:
            item_vals = tree_mang.item(sel[0])["values"]
            item_id = item_vals[0]
        except Exception:
            messagebox.showerror("Abrir Carta Gráfica", "Falha ao obter a seleção.")
            return

        try:
            conn = get_conn(); cur = conn.cursor()
            cur.execute("SELECT carta_grafica_path FROM mangueiras WHERE id=?", (item_id,))
            row = cur.fetchone(); conn.close()
            path = row[0] if row else None
            if not path:
                messagebox.showinfo("Abrir Carta Gráfica", "Nenhum arquivo vinculado a esta mangueira.")
                return

            # Resolver caminhos relativos e buscar por nome do arquivo caso não encontre
            import os, glob, webbrowser
            if not os.path.isabs(path):
                first_part = str(path).split(os.sep)[0].lower()
                if first_part == MANGUEIRA_DOCS_DIR.lower():
                    base_candidate = os.path.join(os.getcwd(), path)
                else:
                    base_candidate = os.path.join(os.getcwd(), MANGUEIRA_DOCS_DIR, path)
                if os.path.exists(base_candidate):
                    path = base_candidate
                else:
                    # Tentar também na raiz do projeto (Downloads) caso o CWD seja SISTEMA
                    base_file_dir = os.path.dirname(os.path.abspath(__file__))
                    project_root = os.path.abspath(os.path.join(base_file_dir, ".."))
                    if first_part == MANGUEIRA_DOCS_DIR.lower():
                        base_candidate2 = os.path.join(project_root, path)
                    else:
                        base_candidate2 = os.path.join(project_root, MANGUEIRA_DOCS_DIR, path)
                    if os.path.exists(base_candidate2):
                        path = base_candidate2
            if not os.path.exists(path):
                base_name = os.path.basename(path)
                # Busca primeiro no CWD (quando executado pela raiz)
                matches = glob.glob(os.path.join(os.getcwd(), "mangueiras_docs", "**", base_name), recursive=True)
                if matches:
                    path = matches[0]
                # Se não encontrou, buscar também na raiz do projeto (Downloads) quando o CWD for SISTEMA
                if not os.path.exists(path):
                    base_file_dir = os.path.dirname(os.path.abspath(__file__))
                    project_root = os.path.abspath(os.path.join(base_file_dir, ".."))
                    matches2 = glob.glob(os.path.join(project_root, "mangueiras_docs", "**", base_name), recursive=True)
                    if matches2:
                        path = matches2[0]

            if os.path.exists(path):
                try:
                    os.startfile(path)
                except Exception:
                    webbrowser.open(path)
            else:
                messagebox.showwarning("Abrir Carta Gráfica", f"Arquivo não encontrado:\n{path}")
        except Exception as e:
            messagebox.showerror("Abrir Carta Gráfica", f"Erro ao abrir arquivo: {e}")

        # Atualiza a ponte do botão para apontar para a função real
    # Ao final da definição, ligamos o botão à função correta
    try:
        abrir_carta_cmd = abrir_carta_grafica_mangueira_selecionada
    except Exception:
        pass

    # Removido: botões abaixo da tabela para evitar serem "empurrados" fora da janela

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

    # ---------------- Dashboard ----------------
    tab_dash = tb.Frame(tabControl)
    tabControl.add(tab_dash, text="📊 Dashboard")
    dash_frame = criar_dashboard_frame(tab_dash)
    dash_frame.pack(fill="both", expand=True, padx=12, pady=6)

    # ---------------- Relatórios ----------------
    tab_rel = tb.Frame(tabControl)
    tabControl.add(tab_rel, text="📈 Relatórios")

    rel_main = tb.LabelFrame(tab_rel, text="Relatórios e Análises", padding=15)
    rel_main.pack(fill="both", expand=True, padx=12, pady=6)

    tb.Label(rel_main, text="Relatórios de Produção por Mês e Cliente", font=("Arial", 12, "bold")).pack(anchor="w", pady=(0,10))

    def exportar_relatorio_producao():
        try:
            conn = get_conn()
            df = pd.read_sql_query(
                """
                SELECT 
                    strftime('%Y-%m', data_iso) as mes,
                    cliente,
                    COUNT(*) as total_pts
                FROM registros 
                WHERE data_iso >= date('now', '-12 months')
                GROUP BY mes, cliente
                ORDER BY mes, total_pts DESC
                """,
                conn,
            )
            conn.close()

            if not df.empty:
                filename = filedialog.asksaveasfilename(
                    defaultextension=".xlsx",
                    filetypes=[("Excel files", "*.xlsx")],
                    title="Salvar Relatório de Produção",
                )
                if filename:
                    df.to_excel(filename, index=False)
                    messagebox.showinfo("Sucesso", f"Relatório exportado com sucesso!\n{filename}")
            else:
                messagebox.showwarning("Aviso", "Nenhum dado disponível para exportação")

        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao exportar relatório: {str(e)}")

    tb.Button(rel_main, text="📊 Exportar Relatório Excel", bootstyle=SUCCESS, command=exportar_relatorio_producao).pack(pady=8)

    # ---------------- Configurações ----------------
    tab_conf = tb.Frame(tabControl)
    tabControl.add(tab_conf, text="⚙️ Configurações")

    conf_main = tb.LabelFrame(tab_conf, text="Configurações do Sistema", padding=15)
    conf_main.pack(fill="x", padx=12, pady=6)

    tb.Label(conf_main, text="Banco de dados atual:").grid(row=0, column=0, sticky="w", padx=6, pady=4)
    db_path_var = tk.StringVar(value=os.path.abspath(DB_FILE))
    tb.Entry(conf_main, textvariable=db_path_var, state="readonly", width=80).grid(row=0, column=1, padx=6, pady=4, sticky="we")

    def alterar_banco():
        global DB_FILE
        new_path = filedialog.askopenfilename(
            title="Selecionar arquivo de banco de dados",
            filetypes=[("Arquivos de banco", "*.db"), ("Todos os arquivos", "*.*")],
        )
        if new_path:
            DB_FILE = new_path
            db_path_var.set(os.path.abspath(DB_FILE))
            messagebox.showinfo("Configuração", "Banco de dados atualizado. Reinicie a aplicação para garantir que todas as conexões usem o novo arquivo.")

    tb.Button(conf_main, text="Alterar Banco...", bootstyle=PRIMARY, command=alterar_banco).grid(row=0, column=2, padx=6, pady=4)

    tb.Label(conf_main, text="Tema (visual)").grid(row=1, column=0, sticky="w", padx=6, pady=4)
    temas = [
        "superhero", "darkly", "flatly", "minty", "cyborg", "solar",
        "journal", "litera", "lumen", "pulse", "sandstone", "simplex",
        "yeti", "morph", "vapor", "cosmo"
    ]
    tema_var = tk.StringVar(value="superhero")
    tema_cb = tb.Combobox(conf_main, values=temas, textvariable=tema_var, width=20)
    tema_cb.grid(row=1, column=1, padx=6, pady=4, sticky="w")

    def aplicar_tema():
        try:
            style = tb.Style()
            style.theme_use(tema_var.get())
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao aplicar tema: {e}")

    tb.Button(conf_main, text="Aplicar Tema", bootstyle=SECONDARY, command=aplicar_tema).grid(row=1, column=2, padx=6, pady=4)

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

    # Inicia polling leve de sincronização entre abas
    try:
        start_sync_polling(root, interval_ms=2000)
    except Exception:
        pass
    return root

# ---------------- Main ----------------
if __name__ == "__main__":
    app = montar_interface()
    app.mainloop()