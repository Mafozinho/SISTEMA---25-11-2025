import tkinter as tk
import ttkbootstrap as tb
from ttkbootstrap.constants import *

def testar_interface():
    try:
        # Criar janela simples de teste
        janela = tb.Window(title="Teste de Interface", themename="flatly", size=(300, 200))
        
        # Adicionar label
        label = tb.Label(janela, text="Interface Tkinter/TTKBootstrap funcionando!", font=("Arial", 12))
        label.pack(pady=20)
        
        # Adicionar botão
        botao = tb.Button(janela, text="Fechar", command=janela.destroy, bootstyle=SUCCESS)
        botao.pack(pady=10)
        
        print("Interface aberta com sucesso!")
        janela.mainloop()
        
    except Exception as e:
        print(f"Erro ao abrir interface: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    testar_interface()