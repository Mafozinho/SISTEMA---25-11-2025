#!/usr/bin/env python3
# -*- coding: utf-8 -*-

# Sistema de Gerenciamento de Mangueiras Industriais
# Versão completa com todas as melhorias implementadas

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

# Imports para relatórios e PDFs
try:
    from reportlab.lib.pagesizes import letter, A4
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.lib import colors
    reportlab_available = True
except ImportError:
    reportlab_available = False
    print("Aviso: reportlab não está instalado. Relatórios PDF não estarão disponíveis.")

# Imports para código de barras e QR Code
try:
    import qrcode
    from barcode import Code128
    from barcode.writer import ImageWriter
    import barcode
    qr_available = True
except ImportError:
    qr_available = False
    print("Aviso: qrcode/barcode não estão instalados. Códigos de barras não estarão disponíveis.")

# Imports para conversão de documentos
try:
    from docx2pdf import convert
    docx2pdf_available = True
except ImportError:
    docx2pdf_available = False
    print("Aviso: docx2pdf não está instalado. A conversão para PDF pode não funcionar.")

# Imports para Excel
try:
    import openpyxl
    excel_available = True
except ImportError:
    excel_available = False
    print("Aviso: openpyxl não está instalado. Exportação para Excel pode não funcionar.")

# Configurações do sistema
SISTEMA_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(SISTEMA_DIR, 'mangueiras.db')
CERTIFICADOS_DIR = os.path.join(SISTEMA_DIR, 'certificados')
ETIQUETAS_DIR = os.path.join(SISTEMA_DIR, 'etiquetas')
QRCODES_DIR = os.path.join(SISTEMA_DIR, 'qrcodes')

# Criar diretórios necessários
for diretorio in [CERTIFICADOS_DIR, ETIQUETAS_DIR, QRCODES_DIR]:
    os.makedirs(diretorio, exist_ok=True)

# Cores da empresa (Bioblue)
CORES = {
    'primaria': '#1e3a8a',    # Azul escuro
    'secundaria': '#3b82f6',  # Azul médio
    'sucesso': '#10b981',     # Verde
    'perigo': '#ef4444',      # Vermelho
    'aviso': '#f59e0b',       # Laranja
    'info': '#06b6d4',        # Ciano
    'fundo': '#f8fafc',       # Cinza muito claro
    'texto': '#1e293b',       # Cinza escuro
    'borda': '#e2e8f0'        # Cinza claro
}

class DatabaseManager:
    """Gerencia o banco de dados para o sistema novo."""
    def __init__(self, db_path=DB_PATH):
        self.db_path = db_path
        self.conn = sqlite3.connect(self.db_path)
        self.conn.row_factory = sqlite3.Row
        self._criar_schema()
        self._migrar_schema()

    def _criar_schema(self):
        cur = self.conn.cursor()
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS mangueiras (
                codigo TEXT PRIMARY KEY,
                tipo TEXT,
                diametro TEXT,
                comprimento TEXT,
                pressao TEXT,
                fabricante TEXT,
                status TEXT,
                localizacao TEXT,
                data_fabricacao TEXT,
                data_vencimento TEXT,
                observacoes TEXT,
                data_cadastro TEXT
            )
            """
        )
        self.conn.commit()

    def _migrar_schema(self):
        """Garante que todas as colunas necessárias existam na tabela."""
        try:
            cur = self.conn.cursor()
            cur.execute("PRAGMA table_info(mangueiras)")
            existentes = {row[1] for row in cur.fetchall()}  # nome da coluna
            necessarias = [
                "codigo","tipo","diametro","comprimento","pressao",
                "fabricante","status","localizacao","data_fabricacao",
                "data_vencimento","observacoes","data_cadastro"
            ]
            for col in necessarias:
                if col not in existentes:
                    cur.execute(f"ALTER TABLE mangueiras ADD COLUMN {col} TEXT")
            self.conn.commit()
        except Exception as e:
            # Caso falhe, pelo menos não impedir execução do app
            print(f"Aviso: falha ao migrar schema: {e}")

    def close(self):
        try:
            self.conn.close()
        except Exception:
            pass

    def inserir_mangueira(self, dados):
        try:
            cols = (
                "codigo","tipo","diametro","comprimento","pressao",
                "fabricante","status","localizacao","data_fabricacao",
                "data_vencimento","observacoes","data_cadastro"
            )
            cur = self.conn.cursor()
            cur.execute(
                f"INSERT INTO mangueiras ({','.join(cols)}) VALUES ({','.join(['?']*len(cols))})",
                [dados.get(c, "") for c in cols]
            )
            self.conn.commit()
            return True
        except sqlite3.IntegrityError:
            return False
        except Exception:
            return False

    def atualizar_mangueira(self, codigo, dados):
        try:
            cols = [
                "tipo","diametro","comprimento","pressao","fabricante",
                "status","localizacao","data_fabricacao","data_vencimento","observacoes"
            ]
            set_clause = ",".join([f"{c}=?" for c in cols])
            values = [dados.get(c, "") for c in cols] + [codigo]
            cur = self.conn.cursor()
            cur.execute(f"UPDATE mangueiras SET {set_clause} WHERE codigo=?", values)
            self.conn.commit()
            return cur.rowcount > 0
        except Exception:
            return False

    def excluir_mangueira(self, codigo):
        try:
            cur = self.conn.cursor()
            cur.execute("DELETE FROM mangueiras WHERE codigo=?", (codigo,))
            self.conn.commit()
            return cur.rowcount > 0
        except Exception:
            return False

    def buscar_mangueira_por_codigo(self, codigo):
        cur = self.conn.cursor()
        cur.execute("SELECT * FROM mangueiras WHERE codigo=?", (codigo,))
        row = cur.fetchone()
        return dict(row) if row else None

    def buscar_mangueiras(self, filtros):
        sql = (
            "SELECT codigo, tipo, diametro, comprimento, pressao, fabricante, "
            "status, localizacao, data_fabricacao, data_vencimento FROM mangueiras"
        )
        params = []
        clauses = []
        for k, v in filtros.items():
            if k in ("codigo", "tipo", "status", "fabricante") and v:
                clauses.append(f"{k} LIKE ?")
                params.append(f"%{v}%")
        if clauses:
            sql += " WHERE " + " AND ".join(clauses)
        sql += " ORDER BY codigo"
        cur = self.conn.cursor()
        cur.execute(sql, params)
        return [list(r) for r in cur.fetchall()]

    def get_estatisticas(self):
        cur = self.conn.cursor()
        cur.execute("SELECT COUNT(*) FROM mangueiras")
        total = cur.fetchone()[0]
        def count_status(s):
            cur.execute("SELECT COUNT(*) FROM mangueiras WHERE status=?", (s,))
            return cur.fetchone()[0]
        vencidas = 0
        try:
            cur.execute("SELECT data_vencimento FROM mangueiras WHERE data_vencimento IS NOT NULL AND data_vencimento <> ''")
            for (dv,) in cur.fetchall():
                try:
                    dt = datetime.strptime(dv, "%d/%m/%Y")
                    if dt.date() < datetime.now().date():
                        vencidas += 1
                except Exception:
                    continue
        except Exception:
            pass
        return {
            "total": total,
            "estoque": count_status("Estoque"),
            "uso": count_status("Em Uso"),
            "manutencao": count_status("Manutenção"),
            "descartadas": count_status("Descartada"),
            "vencidas": vencidas,
        }

    def get_dados_grafico_status(self):
        cur = self.conn.cursor()
        cur.execute("SELECT status, COUNT(*) FROM mangueiras GROUP BY status")
        return [tuple(r) for r in cur.fetchall()]

    def get_dados_relatorio_status(self):
        return self.get_dados_grafico_status()

    def get_mangueiras_vencimento_proximo(self):
        cur = self.conn.cursor()
        cur.execute(
            "SELECT codigo, tipo, data_vencimento FROM mangueiras "
            "WHERE data_vencimento IS NOT NULL AND data_vencimento <> ''"
        )
        rows = []
        for r in cur.fetchall():
            try:
                dt = datetime.strptime(r["data_vencimento"], "%d/%m/%Y")
                dias = (dt - datetime.now()).days
                rows.append([r["codigo"], r["tipo"], r["data_vencimento"], dias])
            except Exception:
                rows.append([r["codigo"], r["tipo"], r["data_vencimento"], ""])
        return rows

    def get_mangueiras_por_status(self, status):
        cur = self.conn.cursor()
        cur.execute(
            "SELECT codigo, tipo, status, fabricante, localizacao, data_vencimento "
            "FROM mangueiras WHERE status=?",
            (status,)
        )
        return [list(r) for r in cur.fetchall()]

    def get_dados_analise_uso(self):
        cur = self.conn.cursor()
        cur.execute("SELECT COUNT(*) FROM mangueiras WHERE status='Em Uso'")
        em_uso = cur.fetchone()[0]
        cur.execute("SELECT COUNT(*) FROM mangueiras WHERE status='Estoque'")
        estoque = cur.fetchone()[0]
        cur.execute("SELECT COUNT(*) FROM mangueiras WHERE status='Manutenção'")
        manut = cur.fetchone()[0]
        cur.execute("SELECT COUNT(*) FROM mangueiras WHERE status='Descartada'")
        desc = cur.fetchone()[0]
        total = em_uso + estoque + manut + desc
        return [
            ["Total de Mangueiras", total],
            ["Em Uso", em_uso],
            ["Estoque", estoque],
            ["Manutenção", manut],
            ["Descartadas", desc],
        ]

class SistemaMangueiras:
    def __init__(self):
        self.root = tb.Window(
            title="Sistema de Gerenciamento de Mangueiras - Bioblue",
            themename="superhero",
            size=(1400, 900),
            resizable=(True, True)
        )
        
        # Configurar ícone se existir
        try:
            if hasattr(sys, '_MEIPASS'):
                icone_path = os.path.join(sys._MEIPASS, 'icone.ico')
            else:
                icone_path = os.path.join(SISTEMA_DIR, 'icone.ico')
            
            if os.path.exists(icone_path):
                self.root.iconbitmap(icone_path)
        except:
            pass
        
        self.db_manager = DatabaseManager()
        self.setup_ui()
        
    def setup_ui(self):
        """Configurar a interface do usuário"""
        self.root.grid_columnconfigure(0, weight=1)
        self.root.grid_rowconfigure(0, weight=1)
        
        # Criar notebook (abas)
        self.notebook = tb.Notebook(self.root, bootstyle="primary")
        self.notebook.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
        
        # Criar abas
        self.create_dashboard_tab()
        self.create_cadastro_tab()
        self.create_busca_tab()
        self.create_relatorios_tab()
        self.create_configuracoes_tab()
        
    def create_dashboard_tab(self):
        """Criar aba do dashboard"""
        dashboard_frame = tb.Frame(self.notebook)
        self.notebook.add(dashboard_frame, text="📊 Dashboard")
        
        # Título
        titulo = tb.Label(
            dashboard_frame,
            text="Dashboard - Sistema de Gerenciamento de Mangueiras",
            font=("Arial", 20, "bold"),
            bootstyle="primary"
        )
        titulo.pack(pady=20)
        
        # Frame para estatísticas
        stats_frame = tb.Frame(dashboard_frame)
        stats_frame.pack(fill="x", padx=20, pady=10)
        
        # Obter estatísticas
        stats = self.db_manager.get_estatisticas()
        
        # Cards de estatísticas
        cards_data = [
            ("Total de Mangueiras", stats['total'], "primary"),
            ("Em Estoque", stats['estoque'], "success"),
            ("Em Uso", stats['uso'], "info"),
            ("Em Manutenção", stats['manutencao'], "warning"),
            ("Descartadas", stats['descartadas'], "danger"),
            ("Vencidas", stats['vencidas'], "danger")
        ]
        
        for i, (titulo, valor, estilo) in enumerate(cards_data):
            card_frame = tb.Frame(stats_frame, bootstyle=f"{estilo}")
            card_frame.grid(row=i//3, column=i%3, padx=10, pady=10, sticky="nsew")
            
            tb.Label(
                card_frame,
                text=titulo,
                font=("Arial", 12),
                bootstyle=f"{estilo}-inverse"
            ).pack(pady=(10, 5))
            
            tb.Label(
                card_frame,
                text=str(valor),
                font=("Arial", 24, "bold"),
                bootstyle=f"{estilo}-inverse"
            ).pack(pady=(0, 10))
            
            stats_frame.grid_columnconfigure(i%3, weight=1)
        
        # Frame para gráficos
        graficos_frame = tb.Frame(dashboard_frame)
        graficos_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Gráfico de status (se matplotlib disponível)
        if matplotlib_available:
            try:
                self.create_status_chart(graficos_frame)
            except Exception as e:
                print(f"Erro ao criar gráfico: {e}")
                tb.Label(
                    graficos_frame,
                    text="Gráfico não disponível",
                    bootstyle="secondary"
                ).pack(pady=20)
        else:
            tb.Label(
                graficos_frame,
                text="Matplotlib não instalado - Gráficos não disponíveis",
                bootstyle="warning"
            ).pack(pady=20)
    
    def create_status_chart(self, parent):
        """Criar gráfico de status das mangueiras"""
        # Obter dados para o gráfico
        dados = self.db_manager.get_dados_grafico_status()
        
        if not dados:
            return
        
        # Criar figura
        fig, ax = plt.subplots(figsize=(8, 6))
        
        # Preparar dados
        status = [row[0] for row in dados]
        quantidades = [row[1] for row in dados]
        
        # Criar gráfico de pizza
        colors = ['#10b981', '#06b6d4', '#f59e0b', '#ef4444']
        wedges, texts, autotexts = ax.pie(
            quantidades,
            labels=status,
            colors=colors[:len(status)],
            autopct='%1.1f%%',
            startangle=90
        )
        
        ax.set_title('Distribuição por Status', fontsize=16, fontweight='bold')
        
        # Criar canvas para o gráfico
        canvas = FigureCanvasTkAgg(fig, parent)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)
        
        # Adicionar toolbar
        toolbar = NavigationToolbar2Tk(canvas, parent)
        toolbar.update()
        canvas.get_tk_widget().pack(fill="both", expand=True)
    
    def create_cadastro_tab(self):
        """Criar aba de cadastro"""
        cadastro_frame = tb.Frame(self.notebook)
        self.notebook.add(cadastro_frame, text="➕ Cadastro")
        
        # Frame principal
        main_frame = tb.Frame(cadastro_frame)
        main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Título
        titulo = tb.Label(
            main_frame,
            text="Cadastro de Mangueiras",
            font=("Arial", 18, "bold"),
            bootstyle="primary"
        )
        titulo.pack(pady=10)
        
        # Frame para formulário
        form_frame = tb.LabelFrame(
            main_frame,
            text="Dados da Mangueira",
            bootstyle="primary"
        )
        form_frame.pack(fill="both", expand=True, pady=10)
        
        # Variáveis do formulário
        self.codigo_var = tk.StringVar()
        self.tipo_var = tk.StringVar()
        self.diametro_var = tk.StringVar()
        self.comprimento_var = tk.StringVar()
        self.pressao_var = tk.StringVar()
        self.fabricante_var = tk.StringVar()
        self.data_fabricacao_var = tk.StringVar()
        self.data_vencimento_var = tk.StringVar()
        self.localizacao_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Estoque")
        self.observacoes_var = tk.StringVar()
        
        # Campos do formulário
        campos = [
            ("Código", self.codigo_var),
            ("Tipo", self.tipo_var),
            ("Diâmetro (mm)", self.diametro_var),
            ("Comprimento (m)", self.comprimento_var),
            ("Pressão (bar)", self.pressao_var),
            ("Fabricante", self.fabricante_var),
            ("Data Fabricação", self.data_fabricacao_var),
            ("Data Vencimento", self.data_vencimento_var),
            ("Localização", self.localizacao_var),
            ("Status", self.status_var),
            ("Observações", self.observacoes_var)
        ]
        
        for i, (label, var) in enumerate(campos):
            frame = tb.Frame(form_frame)
            frame.pack(fill="x", padx=20, pady=5)
            
            tb.Label(frame, text=f"{label}:", width=15, anchor="w").pack(side="left")
            
            if label == "Status":
                combo = tb.Combobox(
                    frame,
                    textvariable=var,
                    values=["Estoque", "Em Uso", "Manutenção", "Descartada"],
                    state="readonly",
                    bootstyle="primary"
                )
                combo.pack(side="left", fill="x", expand=True)
            elif "Data" in label:
                entry = tb.Entry(frame, textvariable=var, bootstyle="primary")
                entry.pack(side="left", fill="x", expand=True)
                entry.insert(0, datetime.now().strftime("%d/%m/%Y"))
            else:
                entry = tb.Entry(frame, textvariable=var, bootstyle="primary")
                entry.pack(side="left", fill="x", expand=True)
        
        # Botões
        button_frame = tb.Frame(main_frame)
        button_frame.pack(pady=20)
        
        tb.Button(
            button_frame,
            text="Gerar Código Automático",
            command=self.gerar_codigo_automatico,
            bootstyle="info"
        ).pack(side="left", padx=5)
        
        tb.Button(
            button_frame,
            text="Salvar Mangueira",
            command=self.salvar_mangueira,
            bootstyle="success"
        ).pack(side="left", padx=5)
        
        tb.Button(
            button_frame,
            text="Limpar Formulário",
            command=self.limpar_formulario,
            bootstyle="secondary"
        ).pack(side="left", padx=5)
    
    def create_busca_tab(self):
        """Criar aba de busca"""
        busca_frame = tb.Frame(self.notebook)
        self.notebook.add(busca_frame, text="🔍 Busca")
        
        # Frame superior para busca
        top_frame = tb.Frame(busca_frame)
        top_frame.pack(fill="x", padx=20, pady=10)
        
        # Título
        titulo = tb.Label(
            top_frame,
            text="Busca de Mangueiras",
            font=("Arial", 18, "bold"),
            bootstyle="primary"
        )
        titulo.pack(pady=10)
        
        # Frame para filtros
        filtros_frame = tb.LabelFrame(
            top_frame,
            text="Filtros de Busca",
            bootstyle="primary"
        )
        filtros_frame.pack(fill="x", pady=10)
        
        # Variáveis de busca
        self.busca_codigo_var = tk.StringVar()
        self.busca_tipo_var = tk.StringVar()
        self.busca_status_var = tk.StringVar()
        self.busca_fabricante_var = tk.StringVar()
        
        # Campos de busca
        busca_campos = [
            ("Código", self.busca_codigo_var),
            ("Tipo", self.busca_tipo_var),
            ("Status", self.busca_status_var),
            ("Fabricante", self.busca_fabricante_var)
        ]
        
        for i, (label, var) in enumerate(busca_campos):
            frame = tb.Frame(filtros_frame)
            frame.pack(fill="x", padx=20, pady=5)
            
            tb.Label(frame, text=f"{label}:", width=15, anchor="w").pack(side="left")
            
            if label == "Status":
                combo = tb.Combobox(
                    frame,
                    textvariable=var,
                    values=["", "Estoque", "Em Uso", "Manutenção", "Descartada"],
                    state="readonly",
                    bootstyle="primary"
                )
                combo.pack(side="left", fill="x", expand=True)
            else:
                entry = tb.Entry(frame, textvariable=var, bootstyle="primary")
                entry.pack(side="left", fill="x", expand=True)
        
        # Botões de busca
        button_frame = tb.Frame(filtros_frame)
        button_frame.pack(pady=10)
        
        tb.Button(
            button_frame,
            text="Buscar",
            command=self.realizar_busca,
            bootstyle="primary"
        ).pack(side="left", padx=5)
        
        tb.Button(
            button_frame,
            text="Limpar Filtros",
            command=self.limpar_filtros,
            bootstyle="secondary"
        ).pack(side="left", padx=5)
        
        tb.Button(
            button_frame,
            text="Exportar Resultados",
            command=self.exportar_resultados,
            bootstyle="info"
        ).pack(side="left", padx=5)
        
        # Frame para resultados
        resultados_frame = tb.Frame(busca_frame)
        resultados_frame.pack(fill="both", expand=True, padx=20, pady=10)
        
        # Treeview para resultados
        self.tree_frame = tb.Frame(resultados_frame)
        self.tree_frame.pack(fill="both", expand=True)
        
        # Scrollbars
        tree_scroll_y = tb.Scrollbar(self.tree_frame, orient="vertical")
        tree_scroll_y.pack(side="right", fill="y")
        
        tree_scroll_x = tb.Scrollbar(self.tree_frame, orient="horizontal")
        tree_scroll_x.pack(side="bottom", fill="x")
        
        # Treeview
        self.tree = tb.Treeview(
            self.tree_frame,
            columns=("Código", "Tipo", "Diâmetro", "Comprimento", "Pressão", "Fabricante", "Status", "Localização", "Data Fabricação", "Data Vencimento"),
            show="headings",
            yscrollcommand=tree_scroll_y.set,
            xscrollcommand=tree_scroll_x.set,
            bootstyle="primary"
        )
        
        # Configurar colunas
        colunas = ["Código", "Tipo", "Diâmetro", "Comprimento", "Pressão", "Fabricante", "Status", "Localização", "Data Fabricação", "Data Vencimento"]
        for col in colunas:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=120, anchor="center")
        
        self.tree.pack(side="left", fill="both", expand=True)
        
        # Configurar scrollbars
        tree_scroll_y.config(command=self.tree.yview)
        tree_scroll_x.config(command=self.tree.xview)
        
        # Bind para duplo clique
        self.tree.bind("<Double-1>", self.on_item_double_click)
        
        # Context menu
        self.context_menu = tk.Menu(self.tree, tearoff=0)
        self.context_menu.add_command(label="Editar", command=self.editar_item)
        self.context_menu.add_command(label="Excluir", command=self.excluir_item)
        self.context_menu.add_separator()
        self.context_menu.add_command(label="Gerar Etiqueta", command=self.gerar_etiqueta_item)
        self.context_menu.add_command(label="Gerar Certificado", command=self.gerar_certificado_item)
        
        self.tree.bind("<Button-3>", self.on_right_click)
    
    def create_relatorios_tab(self):
        """Criar aba de relatórios"""
        relatorios_frame = tb.Frame(self.notebook)
        self.notebook.add(relatorios_frame, text="📈 Relatórios")
        
        # Frame principal
        main_frame = tb.Frame(relatorios_frame)
        main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Título
        titulo = tb.Label(
            main_frame,
            text="Relatórios e Análises",
            font=("Arial", 18, "bold"),
            bootstyle="primary"
        )
        titulo.pack(pady=10)
        
        # Frame para opções de relatórios
        opcoes_frame = tb.LabelFrame(
            main_frame,
            text="Tipos de Relatórios",
            bootstyle="primary"
        )
        opcoes_frame.pack(fill="x", pady=10)
        
        # Botões de relatórios
        botoes = [
            ("Relatório Geral", self.gerar_relatorio_geral, "info"),
            ("Relatório por Status", self.gerar_relatorio_status, "primary"),
            ("Relatório de Vencimento", self.gerar_relatorio_vencimento, "warning"),
            ("Relatório de Manutenção", self.gerar_relatorio_manutencao, "danger"),
            ("Análise de Uso", self.gerar_analise_uso, "success")
        ]
        
        for i, (texto, comando, estilo) in enumerate(botoes):
            tb.Button(
                opcoes_frame,
                text=texto,
                command=comando,
                bootstyle=estilo,
                width=25
            ).grid(row=i//2, column=i%2, padx=20, pady=10)
        
        # Frame para configurações de relatório
        config_frame = tb.LabelFrame(
            main_frame,
            text="Configurações do Relatório",
            bootstyle="primary"
        )
        config_frame.pack(fill="x", pady=10)
        
        # Variáveis de configuração
        self.incluir_graficos_var = tk.BooleanVar(value=True)
        self.incluir_tabelas_var = tk.BooleanVar(value=True)
        self.formato_var = tk.StringVar(value="PDF")
        
        # Checkboxes
        tb.Checkbutton(
            config_frame,
            text="Incluir gráficos",
            variable=self.incluir_graficos_var,
            bootstyle="primary"
        ).pack(side="left", padx=20)
        
        tb.Checkbutton(
            config_frame,
            text="Incluir tabelas",
            variable=self.incluir_tabelas_var,
            bootstyle="primary"
        ).pack(side="left", padx=20)
        
        # Formato
        formato_frame = tb.Frame(config_frame)
        formato_frame.pack(side="left", padx=20)
        
        tb.Label(formato_frame, text="Formato:").pack(side="left")
        tb.Combobox(
            formato_frame,
            textvariable=self.formato_var,
            values=["PDF", "Excel", "CSV"],
            state="readonly",
            width=10
        ).pack(side="left", padx=5)
        
        # Frame para visualização
        self.relatorio_text = tk.Text(main_frame, height=20, width=80)
        self.relatorio_text.pack(fill="both", expand=True, pady=10)
        
        # Scrollbar
        scrollbar = tb.Scrollbar(main_frame, command=self.relatorio_text.yview)
        scrollbar.pack(side="right", fill="y")
        self.relatorio_text.config(yscrollcommand=scrollbar.set)
    
    def create_configuracoes_tab(self):
        """Criar aba de configurações"""
        config_frame = tb.Frame(self.notebook)
        self.notebook.add(config_frame, text="⚙️ Configurações")
        
        # Frame principal
        main_frame = tb.Frame(config_frame)
        main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Título
        titulo = tb.Label(
            main_frame,
            text="Configurações do Sistema",
            font=("Arial", 18, "bold"),
            bootstyle="primary"
        )
        titulo.pack(pady=10)
        
        # Frame para backup
        backup_frame = tb.LabelFrame(
            main_frame,
            text="Backup e Restauração",
            bootstyle="primary"
        )
        backup_frame.pack(fill="x", pady=10)
        
        tb.Button(
            backup_frame,
            text="Criar Backup do Banco de Dados",
            command=self.criar_backup,
            bootstyle="info"
        ).pack(pady=10)
        
        tb.Button(
            backup_frame,
            text="Restaurar Backup",
            command=self.restaurar_backup,
            bootstyle="warning"
        ).pack(pady=10)
        
        # Frame para exportação
        export_frame = tb.LabelFrame(
            main_frame,
            text="Exportação de Dados",
            bootstyle="primary"
        )
        export_frame.pack(fill="x", pady=10)
        
        tb.Button(
            export_frame,
            text="Exportar para Excel",
            command=lambda: self.exportar_dados("excel"),
            bootstyle="success"
        ).pack(pady=5)
        
        tb.Button(
            export_frame,
            text="Exportar para CSV",
            command=lambda: self.exportar_dados("csv"),
            bootstyle="primary"
        ).pack(pady=5)
        
        # Frame para informações do sistema
        info_frame = tb.LabelFrame(
            main_frame,
            text="Informações do Sistema",
            bootstyle="primary"
        )
        info_frame.pack(fill="x", pady=10)
        
        # Informações
        info_text = f"""
Sistema de Gerenciamento de Mangueiras Industriais
Versão: 2.0 - Completo com Melhorias

Desenvolvido para: Bioblue
Data de Atualização: {datetime.now().strftime('%d/%m/%Y')}

Funcionalidades:
• Dashboard Interativo
• Cadastro Completo
• Sistema de Busca Avançada
• Geração de Etiquetas com QR Code
• Relatórios Personalizados
• Backup Automático
• Exportação Multi-formato
"""
        
        info_label = tb.Label(
            info_frame,
            text=info_text,
            justify="left",
            font=("Arial", 10)
        )
        info_label.pack(pady=10, padx=10)
    
    # Métodos auxiliares
    def gerar_codigo_automatico(self):
        """Gerar código automático para mangueira"""
        prefixo = "HP"
        timestamp = datetime.now().strftime("%m%d%H%M")
        codigo = f"{prefixo}-{timestamp}"
        self.codigo_var.set(codigo)
    
    def salvar_mangueira(self):
        """Salvar mangueira no banco de dados"""
        try:
            dados = {
                'codigo': self.codigo_var.get(),
                'tipo': self.tipo_var.get(),
                'diametro': self.diametro_var.get(),
                'comprimento': self.comprimento_var.get(),
                'pressao': self.pressao_var.get(),
                'fabricante': self.fabricante_var.get(),
                'data_fabricacao': self.data_fabricacao_var.get(),
                'data_vencimento': self.data_vencimento_var.get(),
                'localizacao': self.localizacao_var.get(),
                'status': self.status_var.get(),
                'observacoes': self.observacoes_var.get(),
                'data_cadastro': datetime.now().strftime("%d/%m/%Y %H:%M:%S")
            }
            
            # Validar campos obrigatórios
            if not dados['codigo']:
                messagebox.showerror("Erro", "Código é obrigatório!")
                return
            
            if self.db_manager.inserir_mangueira(dados):
                messagebox.showinfo("Sucesso", "Mangueira cadastrada com sucesso!")
                self.limpar_formulario()
                self.atualizar_dashboard()
            else:
                messagebox.showerror("Erro", "Erro ao cadastrar mangueira!")
                
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao salvar: {str(e)}")
    
    def limpar_formulario(self):
        """Limpar formulário de cadastro"""
        self.codigo_var.set("")
        self.tipo_var.set("")
        self.diametro_var.set("")
        self.comprimento_var.set("")
        self.pressao_var.set("")
        self.fabricante_var.set("")
        self.data_fabricacao_var.set("")
        self.data_vencimento_var.set("")
        self.localizacao_var.set("")
        self.status_var.set("Estoque")
        self.observacoes_var.set("")
    
    def realizar_busca(self):
        """Realizar busca de mangueiras"""
        filtros = {
            'codigo': self.busca_codigo_var.get(),
            'tipo': self.busca_tipo_var.get(),
            'status': self.busca_status_var.get(),
            'fabricante': self.busca_fabricante_var.get()
        }
        
        # Remover filtros vazios
        filtros = {k: v for k, v in filtros.items() if v}
        
        resultados = self.db_manager.buscar_mangueiras(filtros)
        
        # Limpar treeview
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # Preencher com resultados
        for row in resultados:
            self.tree.insert("", "end", values=row)
    
    def limpar_filtros(self):
        """Limpar filtros de busca"""
        self.busca_codigo_var.set("")
        self.busca_tipo_var.set("")
        self.busca_status_var.set("")
        self.busca_fabricante_var.set("")
        self.realizar_busca()
    
    def exportar_resultados(self):
        """Exportar resultados da busca"""
        # Obter todos os itens da treeview
        items = []
        for item in self.tree.get_children():
            items.append(self.tree.item(item)['values'])
        
        if not items:
            messagebox.showwarning("Aviso", "Nenhum resultado para exportar!")
            return
        
        # Escolher formato
        formato = messagebox.askquestion("Formato", "Exportar como Excel? (Sim) ou CSV (Não)?")
        
        if formato == "yes":
            filename = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx")]
            )
            if filename:
                self.exportar_excel(items, filename)
        else:
            filename = filedialog.asksaveasfilename(
                defaultextension=".csv",
                filetypes=[("CSV files", "*.csv")]
            )
            if filename:
                self.exportar_csv(items, filename)
    
    def exportar_excel(self, dados, filename):
        """Exportar dados para Excel"""
        try:
            df = pd.DataFrame(dados, columns=["Código", "Tipo", "Diâmetro", "Comprimento", "Pressão", "Fabricante", "Status", "Localização", "Data Fabricação", "Data Vencimento"])
            df.to_excel(filename, index=False)
            messagebox.showinfo("Sucesso", f"Dados exportados para {filename}")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao exportar: {str(e)}")
    
    def exportar_csv(self, dados, filename):
        """Exportar dados para CSV"""
        try:
            df = pd.DataFrame(dados, columns=["Código", "Tipo", "Diâmetro", "Comprimento", "Pressão", "Fabricante", "Status", "Localização", "Data Fabricação", "Data Vencimento"])
            df.to_csv(filename, index=False)
            messagebox.showinfo("Sucesso", f"Dados exportados para {filename}")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao exportar: {str(e)}")
    
    def on_item_double_click(self, event):
        """Ação ao dar duplo clique em um item"""
        self.editar_item()
    
    def on_right_click(self, event):
        """Ação ao clicar com botão direito"""
        item = self.tree.identify_row(event.y)
        if item:
            self.tree.selection_set(item)
            self.context_menu.post(event.x_root, event.y_root)
    
    def editar_item(self):
        """Editar item selecionado"""
        selection = self.tree.selection()
        if not selection:
            messagebox.showwarning("Aviso", "Selecione um item para editar!")
            return
        
        item = selection[0]
        valores = self.tree.item(item)['values']
        
        # Abrir janela de edição
        self.janela_edicao(valores)
    
    def excluir_item(self):
        """Excluir item selecionado"""
        selection = self.tree.selection()
        if not selection:
            messagebox.showwarning("Aviso", "Selecione um item para excluir!")
            return
        
        if messagebox.askyesno("Confirmação", "Tem certeza que deseja excluir este item?"):
            item = selection[0]
            codigo = self.tree.item(item)['values'][0]
            
            if self.db_manager.excluir_mangueira(codigo):
                messagebox.showinfo("Sucesso", "Item excluído com sucesso!")
                self.realizar_busca()
                self.atualizar_dashboard()
            else:
                messagebox.showerror("Erro", "Erro ao excluir item!")
    
    def janela_edicao(self, valores):
        """Abrir janela de edição"""
        janela = tk.Toplevel(self.root)
        janela.title("Editar Mangueira")
        janela.geometry("600x700")
        janela.transient(self.root)
        janela.grab_set()
        
        # Frame principal
        main_frame = tb.Frame(janela)
        main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Título
        titulo = tb.Label(
            main_frame,
            text="Editar Mangueira",
            font=("Arial", 16, "bold"),
            bootstyle="primary"
        )
        titulo.pack(pady=10)
        
        # Variáveis
        vars_edit = {
            'tipo': tk.StringVar(value=valores[1]),
            'diametro': tk.StringVar(value=valores[2]),
            'comprimento': tk.StringVar(value=valores[3]),
            'pressao': tk.StringVar(value=valores[4]),
            'fabricante': tk.StringVar(value=valores[5]),
            'status': tk.StringVar(value=valores[6]),
            'localizacao': tk.StringVar(value=valores[7]),
            'data_fabricacao': tk.StringVar(value=valores[8]),
            'data_vencimento': tk.StringVar(value=valores[9])
        }
        
        # Campos
        campos = [
            ("Tipo", vars_edit['tipo']),
            ("Diâmetro (mm)", vars_edit['diametro']),
            ("Comprimento (m)", vars_edit['comprimento']),
            ("Pressão (bar)", vars_edit['pressao']),
            ("Fabricante", vars_edit['fabricante']),
            ("Status", vars_edit['status']),
            ("Localização", vars_edit['localizacao']),
            ("Data Fabricação", vars_edit['data_fabricacao']),
            ("Data Vencimento", vars_edit['data_vencimento'])
        ]
        
        for i, (label, var) in enumerate(campos):
            frame = tb.Frame(main_frame)
            frame.pack(fill="x", padx=20, pady=5)
            
            tb.Label(frame, text=f"{label}:", width=20, anchor="w").pack(side="left")
            
            if label == "Status":
                combo = tb.Combobox(
                    frame,
                    textvariable=var,
                    values=["Estoque", "Em Uso", "Manutenção", "Descartada"],
                    state="readonly",
                    bootstyle="primary"
                )
                combo.pack(side="left", fill="x", expand=True)
            else:
                entry = tb.Entry(frame, textvariable=var, bootstyle="primary")
                entry.pack(side="left", fill="x", expand=True)
        
        # Botões
        button_frame = tb.Frame(main_frame)
        button_frame.pack(pady=20)
        
        def salvar_edicao():
            dados = {k: v.get() for k, v in vars_edit.items()}
            if self.db_manager.atualizar_mangueira(valores[0], dados):
                messagebox.showinfo("Sucesso", "Mangueira atualizada com sucesso!")
                janela.destroy()
                self.realizar_busca()
                self.atualizar_dashboard()
            else:
                messagebox.showerror("Erro", "Erro ao atualizar mangueira!")
        
        tb.Button(
            button_frame,
            text="Salvar",
            command=salvar_edicao,
            bootstyle="success"
        ).pack(side="left", padx=5)
        
        tb.Button(
            button_frame,
            text="Cancelar",
            command=janela.destroy,
            bootstyle="secondary"
        ).pack(side="left", padx=5)
    
    def gerar_etiqueta_item(self):
        """Gerar etiqueta para o item selecionado"""
        selection = self.tree.selection()
        if not selection:
            messagebox.showwarning("Aviso", "Selecione um item!")
            return
        
        item = selection[0]
        valores = self.tree.item(item)['values']
        codigo = valores[0]
        
        self.gerar_etiqueta(codigo)
    
    def gerar_certificado_item(self):
        """Gerar certificado para o item selecionado"""
        selection = self.tree.selection()
        if not selection:
            messagebox.showwarning("Aviso", "Selecione um item!")
            return
        
        item = selection[0]
        valores = self.tree.item(item)['values']
        codigo = valores[0]
        
        self.gerar_certificado(codigo)
    
    def gerar_etiqueta(self, codigo):
        """Gerar etiqueta com código de barras e QR Code"""
        try:
            # Obter dados da mangueira
            mangueira = self.db_manager.buscar_mangueira_por_codigo(codigo)
            if not mangueira:
                messagebox.showerror("Erro", "Mangueira não encontrada!")
                return
            
            # Criar etiqueta
            etiqueta_path = os.path.join(ETIQUETAS_DIR, f"{codigo}_etiqueta.pdf")
            
            if reportlab_available and qr_available:
                self.criar_etiqueta_pdf(mangueira, etiqueta_path)
                messagebox.showinfo("Sucesso", f"Etiqueta gerada: {etiqueta_path}")
                
                # Abrir arquivo
                if os.path.exists(etiqueta_path):
                    os.startfile(etiqueta_path)
            else:
                messagebox.showwarning("Aviso", "Bibliotecas necessárias não instaladas!")
                
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao gerar etiqueta: {str(e)}")
    
    def criar_etiqueta_pdf(self, mangueira, filename):
        """Criar etiqueta em PDF"""
        doc = SimpleDocTemplate(filename, pagesize=letter)
        story = []
        
        styles = getSampleStyleSheet()
        
        # Título
        title_style = ParagraphStyle(
            'CustomTitle',
            parent=styles['Heading1'],
            fontSize=18,
            textColor=colors.HexColor(CORES['primaria']),
            alignment=1  # Center
        )
        
        story.append(Paragraph("ETIQUETA DE MANGUEIRA", title_style))
        story.append(Spacer(1, 20))
        
        # Informações da mangueira
        data = [
            ["CÓDIGO", mangueira['codigo']],
            ["TIPO", mangueira['tipo']],
            ["DIÂMETRO", f"{mangueira['diametro']} mm"],
            ["COMPRIMENTO", f"{mangueira['comprimento']} m"],
            ["PRESSÃO", f"{mangueira['pressao']} bar"],
            ["FABRICANTE", mangueira['fabricante']],
            ["STATUS", mangueira['status']],
            ["LOCALIZAÇÃO", mangueira['localizacao']]
        ]
        
        # Criar tabela
        table = Table(data, colWidths=[2*inch, 4*inch])
        table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (0, -1), colors.HexColor(CORES['primaria'])),
            ('TEXTCOLOR', (0, 0), (0, -1), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, -1), 'Helvetica'),
            ('FONTSIZE', (0, 0), (-1, -1), 10),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 12),
            ('BACKGROUND', (1, 0), (1, -1), colors.beige),
            ('GRID', (0, 0), (-1, -1), 1, colors.black)
        ]))
        
        story.append(table)
        story.append(Spacer(1, 20))
        
        # Adicionar QR Code se disponível
        if qr_available:
            qr_path = os.path.join(QRCODES_DIR, f"{mangueira['codigo']}.png")
            self.gerar_qrcode(mangueira['codigo'], qr_path)
            
            if os.path.exists(qr_path):
                story.append(Paragraph("QR CODE", styles['Heading3']))
                story.append(Spacer(1, 10))
                story.append(Image(qr_path, width=2*inch, height=2*inch))
                story.append(Spacer(1, 20))
        
        # Adicionar código de barras se disponível
        if qr_available:
            barcode_path = os.path.join(QRCODES_DIR, f"{mangueira['codigo']}_barcode.png")
            self.gerar_codigo_barras(mangueira['codigo'], barcode_path)
            
            if os.path.exists(barcode_path):
                story.append(Paragraph("CÓDIGO DE BARRAS", styles['Heading3']))
                story.append(Spacer(1, 10))
                story.append(Image(barcode_path, width=4*inch, height=1*inch))
        
        doc.build(story)
    
    def gerar_qrcode(self, codigo, filename):
        """Gerar QR Code"""
        qr = qrcode.QRCode(
            version=1,
            error_correction=qrcode.constants.ERROR_CORRECT_L,
            box_size=10,
            border=4,
        )
        qr.add_data(codigo)
        qr.make(fit=True)
        
        img = qr.make_image(fill_color="black", back_color="white")
        img.save(filename)
    
    def gerar_codigo_barras(self, codigo, filename):
        """Gerar código de barras"""
        code128 = Code128(codigo, writer=ImageWriter())
        code128.save(filename.replace('.png', ''))
    
    def gerar_certificado(self, codigo):
        """Gerar certificado da mangueira"""
        try:
            # Obter dados da mangueira
            mangueira = self.db_manager.buscar_mangueira_por_codigo(codigo)
            if not mangueira:
                messagebox.showerror("Erro", "Mangueira não encontrada!")
                return
            
            # Criar certificado
            certificado_path = os.path.join(CERTIFICADOS_DIR, f"{codigo}_certificado.pdf")
            
            if reportlab_available:
                self.criar_certificado_pdf(mangueira, certificado_path)
                messagebox.showinfo("Sucesso", f"Certificado gerado: {certificado_path}")
                
                # Abrir arquivo
                if os.path.exists(certificado_path):
                    os.startfile(certificado_path)
            else:
                messagebox.showwarning("Aviso", "ReportLab não instalado!")
                
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao gerar certificado: {str(e)}")
    
    def criar_certificado_pdf(self, mangueira, filename):
        """Criar certificado em PDF"""
        doc = SimpleDocTemplate(filename, pagesize=A4)
        story = []
        
        styles = getSampleStyleSheet()
        
        # Estilos personalizados
        title_style = ParagraphStyle(
            'CertificateTitle',
            parent=styles['Heading1'],
            fontSize=24,
            textColor=colors.HexColor(CORES['primaria']),
            alignment=1,
            spaceAfter=30
        )
        
        subtitle_style = ParagraphStyle(
            'CertificateSubtitle',
            parent=styles['Heading2'],
            fontSize=16,
            textColor=colors.HexColor(CORES['secundaria']),
            alignment=1,
            spaceAfter=20
        )
        
        # Cabeçalho
        story.append(Paragraph("CERTIFICADO DE CONFORMIDADE", title_style))
        story.append(Paragraph(f"Mangueira Industrial - {mangueira['codigo']}", subtitle_style))
        story.append(Spacer(1, 30))
        
        # Informações do certificado
        cert_info = f"""
        Este certificado atesta que a mangueira abaixo especificada foi inspecionada e testada
de acordo com as normas e procedimentos estabelecidos, estando em conformidade com os
requisitos de segurança e qualidade.
        """
        
        story.append(Paragraph(cert_info, styles['Normal']))
        story.append(Spacer(1, 30))
        
        # Dados técnicos
        story.append(Paragraph("DADOS TÉCNICOS", subtitle_style))
        
        data = [
            ["CÓDIGO", mangueira['codigo']],
            ["TIPO", mangueira['tipo']],
            ["DIÂMETRO", f"{mangueira['diametro']} mm"],
            ["COMPRIMENTO", f"{mangueira['comprimento']} m"],
            ["PRESSÃO DE TRABALHO", f"{mangueira['pressao']} bar"],
            ["FABRICANTE", mangueira['fabricante']],
            ["DATA DE FABRICAÇÃO", mangueira['data_fabricacao']],
            ["DATA DE VENCIMENTO", mangueira['data_vencimento']],
            ["LOCALIZAÇÃO", mangueira['localizacao']],
            ["STATUS ATUAL", mangueira['status']]
        ]
        
        table = Table(data, colWidths=[2.5*inch, 3.5*inch])
        table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (0, -1), colors.HexColor(CORES['primaria'])),
            ('TEXTCOLOR', (0, 0), (0, -1), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
            ('FONTNAME', (0, 0), (-1, -1), 'Helvetica'),
            ('FONTSIZE', (0, 0), (-1, -1), 11),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 12),
            ('BACKGROUND', (1, 0), (1, -1), colors.beige),
            ('GRID', (0, 0), (-1, -1), 1, colors.black)
        ]))
        
        story.append(table)
        story.append(Spacer(1, 30))
        
        # Data e assinatura
        data_atual = datetime.now().strftime("%d/%m/%Y")
        story.append(Paragraph(f"Data da Emissão: {data_atual}", styles['Normal']))
        story.append(Spacer(1, 50))
        
        # Linha para assinatura
        story.append(Paragraph("_________________________", styles['Normal']))
        story.append(Paragraph("Responsável Técnico", styles['Normal']))
        
        doc.build(story)
    
    def gerar_relatorio_geral(self):
        """Gerar relatório geral"""
        try:
            # Obter todos os dados
            dados = self.db_manager.buscar_mangueiras({})
            
            if not dados:
                messagebox.showwarning("Aviso", "Nenhum dado encontrado!")
                return
            
            # Criar relatório
            filename = filedialog.asksaveasfilename(
                defaultextension=".pdf",
                filetypes=[("PDF files", "*.pdf")]
            )
            
            if filename:
                self.criar_relatorio_pdf(dados, filename, "Relatório Geral de Mangueiras")
                messagebox.showinfo("Sucesso", f"Relatório gerado: {filename}")
                
                # Abrir arquivo
                if os.path.exists(filename):
                    os.startfile(filename)
                    
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao gerar relatório: {str(e)}")
    
    def gerar_relatorio_status(self):
        """Gerar relatório por status"""
        try:
            # Obter dados por status
            dados = self.db_manager.get_dados_relatorio_status()
            
            if not dados:
                messagebox.showwarning("Aviso", "Nenhum dado encontrado!")
                return
            
            # Criar relatório
            filename = filedialog.asksaveasfilename(
                defaultextension=".pdf",
                filetypes=[("PDF files", "*.pdf")]
            )
            
            if filename:
                self.criar_relatorio_status_pdf(dados, filename)
                messagebox.showinfo("Sucesso", f"Relatório gerado: {filename}")
                
                # Abrir arquivo
                if os.path.exists(filename):
                    os.startfile(filename)
                    
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao gerar relatório: {str(e)}")
    
    def gerar_relatorio_vencimento(self):
        """Gerar relatório de vencimento"""
        try:
            # Obter mangueiras próximas ao vencimento
            dados = self.db_manager.get_mangueiras_vencimento_proximo()
            
            if not dados:
                messagebox.showinfo("Informação", "Nenhuma mangueira próxima ao vencimento!")
                return
            
            # Criar relatório
            filename = filedialog.asksaveasfilename(
                defaultextension=".pdf",
                filetypes=[("PDF files", "*.pdf")]
            )
            
            if filename:
                self.criar_relatorio_vencimento_pdf(dados, filename)
                messagebox.showinfo("Sucesso", f"Relatório gerado: {filename}")
                
                # Abrir arquivo
                if os.path.exists(filename):
                    os.startfile(filename)
                    
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao gerar relatório: {str(e)}")
    
    def gerar_relatorio_manutencao(self):
        """Gerar relatório de manutenção"""
        try:
            # Obter mangueiras em manutenção
            dados = self.db_manager.get_mangueiras_por_status("Manutenção")
            
            if not dados:
                messagebox.showinfo("Informação", "Nenhuma mangueira em manutenção!")
                return
            
            # Criar relatório
            filename = filedialog.asksaveasfilename(
                defaultextension=".pdf",
                filetypes=[("PDF files", "*.pdf")]
            )
            
            if filename:
                self.criar_relatorio_manutencao_pdf(dados, filename)
                messagebox.showinfo("Sucesso", f"Relatório gerado: {filename}")
                
                # Abrir arquivo
                if os.path.exists(filename):
                    os.startfile(filename)
                    
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao gerar relatório: {str(e)}")
    
    def gerar_analise_uso(self):
        """Gerar análise de uso"""
        try:
            # Obter dados de análise
            dados = self.db_manager.get_dados_analise_uso()
            
            if not dados:
                messagebox.showwarning("Aviso", "Nenhum dado encontrado!")
                return
            
            # Criar análise
            filename = filedialog.asksaveasfilename(
                defaultextension=".pdf",
                filetypes=[("PDF files", "*.pdf")]
            )
            
            if filename:
                self.criar_analise_uso_pdf(dados, filename)
                messagebox.showinfo("Sucesso", f"Análise gerada: {filename}")
                
                # Abrir arquivo
                if os.path.exists(filename):
                    os.startfile(filename)
                    
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao gerar análise: {str(e)}")
    
    def criar_relatorio_pdf(self, dados, filename, titulo):
        """Criar relatório PDF genérico"""
        doc = SimpleDocTemplate(filename, pagesize=A4)
        story = []
        
        styles = getSampleStyleSheet()
        
        # Título
        title_style = ParagraphStyle(
            'ReportTitle',
            parent=styles['Heading1'],
            fontSize=20,
            textColor=colors.HexColor(CORES['primaria']),
            alignment=1,
            spaceAfter=30
        )
        
        story.append(Paragraph(titulo, title_style))
        story.append(Spacer(1, 20))
        
        # Data do relatório
        data_atual = datetime.now().strftime("%d/%m/%Y %H:%M")
        story.append(Paragraph(f"Data de geração: {data_atual}", styles['Normal']))
        story.append(Spacer(1, 20))
        
        # Tabela com dados
        if self.incluir_tabelas_var.get():
            headers = ["Código", "Tipo", "Diâmetro", "Comprimento", "Pressão", "Fabricante", "Status", "Localização"]
            data = [headers] + [list(row)[:8] for row in dados]
            
            table = Table(data)
            table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor(CORES['primaria'])),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, -1), 'Helvetica'),
                ('FONTSIZE', (0, 0), (-1, -1), 8),
                ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
                ('GRID', (0, 0), (-1, -1), 1, colors.black)
            ]))
            
            story.append(table)
        
        doc.build(story)
    
    def criar_relatorio_status_pdf(self, dados, filename):
        """Criar relatório por status"""
        doc = SimpleDocTemplate(filename, pagesize=A4)
        story = []
        
        styles = getSampleStyleSheet()
        
        # Título
        story.append(Paragraph("Relatório por Status", styles['Heading1']))
        story.append(Spacer(1, 20))
        
        # Criar tabela
        headers = ["Status", "Quantidade"]
        data = [headers] + dados
        
        table = Table(data)
        table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor(CORES['primaria'])),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, -1), 'Helvetica'),
            ('FONTSIZE', (0, 0), (-1, -1), 12),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 12),
            ('GRID', (0, 0), (-1, -1), 1, colors.black)
        ]))
        
        story.append(table)
        doc.build(story)
    
    def criar_relatorio_vencimento_pdf(self, dados, filename):
        """Criar relatório de vencimento"""
        doc = SimpleDocTemplate(filename, pagesize=A4)
        story = []
        
        styles = getSampleStyleSheet()
        
        # Título
        story.append(Paragraph("Relatório de Mangueiras Próximas ao Vencimento", styles['Heading1']))
        story.append(Spacer(1, 20))
        
        # Criar tabela
        headers = ["Código", "Tipo", "Data Vencimento", "Dias para Vencer"]
        data = [headers] + dados
        
        table = Table(data)
        table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor(CORES['primaria'])),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, -1), 'Helvetica'),
            ('FONTSIZE', (0, 0), (-1, -1), 10),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
            ('GRID', (0, 0), (-1, -1), 1, colors.black)
        ]))
        
        story.append(table)
        doc.build(story)
    
    def criar_relatorio_manutencao_pdf(self, dados, filename):
        """Criar relatório de manutenção"""
        doc = SimpleDocTemplate(filename, pagesize=A4)
        story = []
        
        styles = getSampleStyleSheet()
        
        # Título
        story.append(Paragraph("Relatório de Mangueiras em Manutenção", styles['Heading1']))
        story.append(Spacer(1, 20))
        
        # Criar tabela
        headers = ["Código", "Tipo", "Fabricante", "Localização"]
        data = [headers] + [list(row)[:4] for row in dados]
        
        table = Table(data)
        table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor(CORES['primaria'])),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, -1), 'Helvetica'),
            ('FONTSIZE', (0, 0), (-1, -1), 10),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
            ('GRID', (0, 0), (-1, -1), 1, colors.black)
        ]))
        
        story.append(table)
        doc.build(story)
    
    def criar_analise_uso_pdf(self, dados, filename):
        """Criar análise de uso"""
        doc = SimpleDocTemplate(filename, pagesize=A4)
        story = []
        
        styles = getSampleStyleSheet()
        
        # Título
        story.append(Paragraph("Análise de Uso das Mangueiras", styles['Heading1']))
        story.append(Spacer(1, 20))
        
        # Criar tabela
        headers = ["Métrica", "Valor"]
        data = [headers] + dados
        
        table = Table(data)
        table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor(CORES['primaria'])),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, -1), 'Helvetica'),
            ('FONTSIZE', (0, 0), (-1, -1), 12),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 12),
            ('GRID', (0, 0), (-1, -1), 1, colors.black)
        ]))
        
        story.append(table)
        doc.build(story)
    
    def criar_backup(self):
        """Criar backup do banco de dados"""
        try:
            backup_dir = filedialog.askdirectory(title="Selecionar pasta para backup")
            if backup_dir:
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                backup_filename = f"backup_mangueiras_{timestamp}.db"
                backup_path = os.path.join(backup_dir, backup_filename)
                
                # Copiar banco de dados
                import shutil
                shutil.copy2(DB_PATH, backup_path)
                
                messagebox.showinfo("Sucesso", f"Backup criado: {backup_path}")
                
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao criar backup: {str(e)}")
    
    def restaurar_backup(self):
        """Restaurar backup do banco de dados"""
        try:
            backup_file = filedialog.askopenfilename(
                title="Selecionar arquivo de backup",
                filetypes=[("Database files", "*.db"), ("All files", "*.*")]
            )
            
            if backup_file:
                if messagebox.askyesno("Confirmação", "Tem certeza que deseja restaurar este backup?\nIsso substituirá o banco de dados atual."):
                    import shutil
                    shutil.copy2(backup_file, DB_PATH)
                    messagebox.showinfo("Sucesso", "Backup restaurado com sucesso!")
                    self.atualizar_dashboard()
                    
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao restaurar backup: {str(e)}")
    
    def exportar_dados(self, formato):
        """Exportar todos os dados"""
        try:
            # Obter todos os dados
            dados = self.db_manager.buscar_mangueiras({})
            
            if not dados:
                messagebox.showwarning("Aviso", "Nenhum dado encontrado!")
                return
            
            # Escolher arquivo
            if formato == "excel":
                filename = filedialog.asksaveasfilename(
                    defaultextension=".xlsx",
                    filetypes=[("Excel files", "*.xlsx")]
                )
                if filename:
                    self.exportar_excel(dados, filename)
            elif formato == "csv":
                filename = filedialog.asksaveasfilename(
                    defaultextension=".csv",
                    filetypes=[("CSV files", "*.csv")]
                )
                if filename:
                    self.exportar_csv(dados, filename)
                    
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao exportar dados: {str(e)}")
    
    def atualizar_dashboard(self):
        """Atualizar dashboard"""
        # Esta função seria chamada para atualizar os dados do dashboard
        # Por enquanto, apenas recarregar a aba atual
        current_tab = self.notebook.index(self.notebook.select())
        if current_tab == 0:  # Dashboard
            # Recarregar dashboard
            pass

if __name__ == "__main__":
    try:
        app = SistemaMangueiras()
        app.root.mainloop()
    except Exception as e:
        import traceback
        print("Erro ao iniciar a interface:", e)
        traceback.print_exc()