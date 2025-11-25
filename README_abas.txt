Novas abas de navegação adicionadas ao sistema "sistema_mangueiras_completo velhor":

Ordem e posicionamento:
- As abas foram inseridas imediatamente após a aba existente "QR / Etiquetas".
- Ordem: "📊 Dashboard" → "📈 Relatórios" → "⚙️ Configurações".

Funcionalidade:
- Navegação por clique entre as abas através do `ttkbootstrap.Notebook`.
- "📊 Dashboard": indicadores mensais (PTS, clientes) e gráfico de produção dos últimos 12 meses; botão para exportar relatório em Excel.
- "📈 Relatórios": área dedicada à exportação de relatórios de produção mensal por cliente em Excel.
- "⚙️ Configurações": visualização e alteração do arquivo de banco de dados (`.db`) e seleção de tema visual.

Padrões técnicos e visuais:
- Implementação segue os componentes e estilo do sistema completo: `ttkbootstrap`, `LabelFrame`, `Button` com `bootstyle`.
- Gráficos integrados via `matplotlib` quando disponível; caso contrário, exibe aviso.

Acessibilidade:
- Textos claros nas abas e elementos; botões e campos focáveis pelo teclado.
- Contrastres mantidos pelo tema padrão (`superhero`) do `ttkbootstrap`.

Testes:
- Testes unitários em `SISTEMA/tests/test_abas.py` verificam presença das abas e navegação/seleção entre elas sem iniciar o `mainloop`.

Observações:
- Alteração de banco de dados requer reiniciar a aplicação para que todas as conexões passem a usar o novo arquivo.
- Para exportações em Excel é necessário `pandas` e `openpyxl` instalados; gráficos requerem `matplotlib`.