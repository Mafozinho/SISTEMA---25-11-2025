#!/usr/bin/env python3
"""
Script wrapper para executar o sistema de mangueiras
"""

import sys
import os

# Adicionar o diretório atual ao path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

try:
    # Executar o sistema versão 'velhor' diretamente (arquivo com espaço no nome)
    print("Iniciando sistema de mangueiras (velhor)...")
    import runpy
    script_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sistema_mangueiras_completo velhor.py")
    if os.path.exists(script_path):
        # O script 'velhor' já cria a interface e chama mainloop por conta própria
        runpy.run_path(script_path, run_name="__main__")
    else:
        print("Arquivo 'sistema_mangueiras_completo velhor.py' não encontrado. Carregando versão fixa...")
        import sistema_mangueiras_fixed as sistema
        print("Criando interface gráfica (fixed)...")
        app = sistema.montar_interface()
        print("Iniciando loop principal...")
        app.mainloop()

except Exception as e:
    print(f"Erro ao executar o sistema: {e}")
    import traceback
    traceback.print_exc()

    # Tentar executar apenas o tkinter básico para ver se o problema é no sistema
    print("\nTentando abrir janela tkinter básica...")
    try:
        import tkinter as tk
        root = tk.Tk()
        root.title("Teste Tkinter")
        tk.Label(root, text="Tkinter está funcionando!").pack(pady=20)
        tk.Button(root, text="Fechar", command=root.destroy).pack()
        root.mainloop()
    except Exception as e2:
        print(f"Erro no tkinter básico: {e2}")