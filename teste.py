import os
import pandas as pd
import math
from prettytable import PrettyTable
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

# ======== CONFIGURAÇÕES ========
ARQUIVO_PLANILHA = "planilha_alunos.xlsx"
PASTA_SAIDA = "site"
PASTA_PAGINAS = os.path.join(PASTA_SAIDA, "pages")
PASTA_PDFS = os.path.join(PASTA_SAIDA, "pdfs")

# Criar pastas
if not os.path.exists(PASTA_SAIDA):
    os.mkdir(PASTA_SAIDA)
if not os.path.exists(PASTA_PAGINAS):
    os.mkdir(PASTA_PAGINAS)
if not os.path.exists(PASTA_PDFS):
    os.mkdir(PASTA_PDFS)

# ======== LER PLANILHA ========
try:
    dados = pd.read_excel(ARQUIVO_PLANILHA, dtype=str)
except Exception as e:
    try:
        ARQUIVO_PLANILHA_CSV = "planilha_alunos.xlsx - planilha_alunos.xlsx.csv"
        dados = pd.read_csv(ARQUIVO_PLANILHA_CSV, dtype=str)
        print(f"Planilha lida como CSV: {ARQUIVO_PLANILHA_CSV}")
    except Exception as e_csv:
        print("Erro ao abrir planilha Excel ou CSV:", e_csv)
        exit()

# Normalizar colunas
dados.columns = [str(c).strip() for c in dados.columns]

def encontrar_coluna(nomes_possiveis, fallback_index):
    for c in dados.columns:
        if any(k in c.lower() for k in nomes_possiveis):
            return c
    return dados.columns[fallback_index]

col_codigo = encontrar_coluna(["codigo", "matr", "registro"], 0)
col_aluno = encontrar_coluna(["aluno", "nome"], 1)
col_turma = encontrar_coluna(["turma", "classe"], 2)
possiveis_media = [c for c in dados.columns if 'media' in c.lower()]
col_media = possiveis_media[0] if len(possiveis_media) > 0 else None

COLUNAS_INFO = [col_codigo, col_aluno, col_turma]
COLUNAS_NOTAS = [c for c in dados.columns if c not in COLUNAS_INFO and c != col_media]

def formatar_valor(valor):
    if pd.isna(valor) or str(valor).strip() == "":
        return "NÃO INFORMADA", False, None
    
    s_valor = str(valor).strip()
    try:
        num = float(s_valor.replace(",", ".").replace(" ", ""))
        return f"{num:.1f}".replace(".", ","), True, num
    except ValueError:
        return s_valor, False, None

# ======== FUNÇÃO PARA GERAR PDF COM PRETTYTABLE ========
def gerar_pdf_prettytable(tabela_pretty, aluno, codigo, linha_excel, caminho_pdf):
    """Gera PDF com a PrettyTable exatamente como aparece no console"""
    
    # Criar o PDF
    c = canvas.Canvas(caminho_pdf, pagesize=A4)
    largura, altura = A4
    
    # Configurações de fonte (Courier para tabela monoespaçada)
    c.setFont("Courier", 8)
    
    # Título
    c.setFont("Courier-Bold", 12)
    c.drawString(50, altura - 50, "RELATORIO INDIVIDUAL - PRETTYTABLE")
    
    c.setFont("Courier", 10)
    c.drawString(50, altura - 70, f"Linha Excel: {linha_excel} (Matricula: {codigo})")
    
    # Converter PrettyTable para string
    tabela_str = str(tabela_pretty)
    linhas = tabela_str.split('\n')
    
    # Desenhar a tabela linha por linha
    c.setFont("Courier", 7)
    y_position = altura - 100
    
    for linha in linhas:
        if y_position < 50:  # Nova página se necessário
            c.showPage()
            c.setFont("Courier", 7)
            y_position = altura - 50
        
        # Limitar caracteres para caber na página
        linha_ajustada = linha[:100]
        c.drawString(50, y_position, linha_ajustada)
        y_position -= 12
    
    # Salvar PDF
    c.save()
    print(f"✅ PDF gerado: {caminho_pdf}")

# ======== EXIBIÇÃO EM CONSOLE E GERAÇÃO DE PDFs ========
print("\n======== EXIBIÇÃO EM CONSOLE (PRETTYTABLE) ========")

for idx, linha in dados.iterrows():
    aluno = formatar_valor(linha[col_aluno])[0]
    codigo = formatar_valor(linha[col_codigo])[0]
    
    print(f"\n--- Aluno na Linha Excel: {idx+2} (Matrícula: {codigo}) ---")
    
    # Criar PrettyTable
    tabela = PrettyTable()
    tabela.field_names = ["CAMPO", "VALOR"]
    tabela.align["CAMPO"] = "l"
    tabela.align["VALOR"] = "r"

    tabela.add_row(["Aluno", aluno])
    tabela.add_row(["Matrícula", codigo])
    tabela.add_row(["Turma", formatar_valor(linha[col_turma])[0]])
    tabela.add_row(["", ""])

    for col in COLUNAS_NOTAS:
        valor_formatado, _, _ = formatar_valor(linha[col])
        tabela.add_row([col, valor_formatado])

    if col_media:
        media_existente_str, _, _ = formatar_valor(linha[col_media])
        tabela.add_row([col_media + " FINAL", media_existente_str])

    # Imprimir no console
    print(tabela)
    
    # Gerar PDF com a mesma tabela
    codigo_limpo = str(codigo).replace(",0", "").replace(" ", "_").replace("/", "_")
    nome_pdf = codigo_limpo + ".pdf"
    caminho_pdf = os.path.join(PASTA_PDFS, nome_pdf)
    gerar_pdf_prettytable(tabela, aluno, codigo, idx+2, caminho_pdf)

# ======== HTML MELHORADO ========
HTML_CABECALHO = """<!DOCTYPE html>
<html lang="pt-br">
<head>
<meta charset="utf-8">
<title>{titulo}</title>
<style>
* {{
    margin: 0;
    padding: 0;
    box-sizing: border-box;
}}

body {{
    font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
    min-height: 100vh;
    padding: 20px;
}}

.container {{
    max-width: 900px;
    margin: 0 auto;
    background: white;
    border-radius: 20px;
    box-shadow: 0 20px 60px rgba(0,0,0,0.3);
    padding: 40px;
    animation: slideIn 0.5s ease-out;
}}

@keyframes slideIn {{
    from {{
        opacity: 0;
        transform: translateY(-30px);
    }}
    to {{
        opacity: 1;
        transform: translateY(0);
    }}
}}

.header {{
    text-align: center;
    margin-bottom: 30px;
    padding-bottom: 20px;
    border-bottom: 3px solid #667eea;
}}

h1 {{
    color: #333;
    font-size: 2em;
    margin-bottom: 10px;
}}

.student-info {{
    background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
    color: white;
    padding: 20px;
    border-radius: 15px;
    margin-bottom: 30px;
    box-shadow: 0 5px 15px rgba(102, 126, 234, 0.3);
}}

.student-info p {{
    font-size: 1.1em;
    margin: 5px 0;
}}

table {{
    width: 100%;
    border-collapse: separate;
    border-spacing: 0;
    margin: 20px 0;
    border-radius: 10px;
    overflow: hidden;
    box-shadow: 0 5px 15px rgba(0,0,0,0.1);
}}

th {{
    background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
    color: white;
    padding: 15px;
    text-align: left;
    font-weight: 600;
    text-transform: uppercase;
    font-size: 0.9em;
    letter-spacing: 1px;
}}

td {{
    padding: 15px;
    border-bottom: 1px solid #eee;
    transition: background 0.3s ease;
}}

tr:hover td {{
    background: #f8f9ff;
}}

tr:last-child td {{
    border-bottom: none;
}}

.nota-baixa {{
    color: #e74c3c;
    font-weight: bold;
    animation: pulse 2s infinite;
}}

.nota-alta {{
    color: #27ae60;
    font-weight: bold;
}}

@keyframes pulse {{
    0%, 100% {{ opacity: 1; }}
    50% {{ opacity: 0.6; }}
}}

.btn {{
    display: inline-block;
    background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
    color: white;
    padding: 12px 30px;
    text-decoration: none;
    border-radius: 25px;
    margin: 10px 5px;
    cursor: pointer;
    border: none;
    font-size: 1em;
    font-weight: 600;
    transition: all 0.3s ease;
    box-shadow: 0 5px 15px rgba(102, 126, 234, 0.4);
}}

.btn:hover {{
    transform: translateY(-2px);
    box-shadow: 0 7px 20px rgba(102, 126, 234, 0.6);
}}

.btn:active {{
    transform: translateY(0);
}}

.calculo {{
    margin-top: 30px;
    padding: 25px;
    border: 2px dashed #667eea;
    background: linear-gradient(135deg, #f8f9ff 0%, #e8ecff 100%);
    border-radius: 15px;
    box-shadow: 0 5px 15px rgba(0,0,0,0.05);
}}

.calculo h3 {{
    color: #667eea;
    margin-bottom: 15px;
}}

.calculo p {{
    margin: 10px 0;
    line-height: 1.6;
}}
</style>
</head>
<body>
<div class="container">
"""

HTML_RODAPE = """
</div>
</body>
</html>
"""

# ======== GERAÇÃO DE PÁGINAS HTML ========
for index, linha in dados.iterrows():
    aluno = linha[col_aluno]
    codigo = linha[col_codigo]
    turma = formatar_valor(linha[col_turma])[0]
    
    # Limpar o código para remover ",0" se existir
    codigo_limpo = str(codigo).replace(",0", "").replace(" ", "_").replace("/", "_")
    nome_arquivo = codigo_limpo + ".html"
    nome_pdf = codigo_limpo + ".pdf"

    conteudo = HTML_CABECALHO.format(titulo=aluno)
    conteudo += f"<a href='../index.html' class='btn'>← Voltar</a>"
    conteudo += f"<a href='../pdfs/{nome_pdf}' class='btn' target='_blank'>📄 Abrir PDF</a>"
    conteudo += f"<div class='header'><h1>📋 Relatório Individual - AT</h1></div>"
    conteudo += f"<div class='student-info'>"
    conteudo += f"<p>👤 <b>Aluno:</b> {aluno}</p>"
    conteudo += f"<p>🎓 <b>Matrícula:</b> {codigo}</p>"
    conteudo += f"<p>📚 <b>Turma:</b> {turma}</p>"
    conteudo += f"</div>"
    
    conteudo += "<table><tr><th>📖 Disciplina</th><th>📊 Nota</th></tr>"

    soma_notas = 0
    cont_notas = 0
    notas_str_calculo = []
    
    for col in dados.columns:
        valor_formatado, is_grade, num_valor = formatar_valor(linha[col])
        valor_display = valor_formatado

        if col in COLUNAS_NOTAS or col == col_media:
            if is_grade and num_valor is not None:
                emoji = "✅" if num_valor >= 6.0 else "⚠️"
                if num_valor >= 6.0:
                    valor_display = f"{emoji} <span class='nota-alta'>{valor_formatado}</span>"
                else:
                    valor_display = f"{emoji} <span class='nota-baixa'>{valor_formatado}</span>"
            
            if col in COLUNAS_NOTAS and is_grade and num_valor is not None:
                soma_notas += num_valor
                cont_notas += 1
                notas_str_calculo.append(valor_formatado)
        
        conteudo += f"<tr><td>{col}</td><td>{valor_display}</td></tr>"

    conteudo += "</table>"
    
    if cont_notas > 0:
        media_calc = soma_notas / cont_notas
        formula = f"({' + '.join(notas_str_calculo)}) / {cont_notas}"
        
        conteudo += f"""
        <div class="calculo">
            <h3>🧮 Cálculo da Média Técnica (AT)</h3>
            <p><b>Fórmula:</b> Média AT = (Soma das Notas) / (Número de Disciplinas)</p>
            <p><b>Conta:</b> {formula}</p>
            <p><b>Resultado:</b> 
        """
        
        media_formatada = f"{media_calc:.1f}".replace(".", ",")
        if media_calc >= 6.0:
            conteudo += f"<span class='nota-alta'>✅ {media_formatada}</span>"
        else:
            conteudo += f"<span class='nota-baixa'>⚠️ {media_formatada}</span>"
            
        conteudo += "</p></div>"

    conteudo += HTML_RODAPE

    caminho_pagina = os.path.join(PASTA_PAGINAS, nome_arquivo)
    with open(caminho_pagina, "w", encoding="utf-8") as arq:
        arq.write(conteudo)

# Gerar index.html melhorado
html_index = f"""<!DOCTYPE html>
<html lang='pt-br'>
<head>
<meta charset='utf-8'>
<title>Relatórios AT - 4ºB</title>
<style>
* {{
    margin: 0;
    padding: 0;
    box-sizing: border-box;
}}

body {{
    font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
    min-height: 100vh;
    padding: 40px 20px;
}}

.container {{
    max-width: 800px;
    margin: 0 auto;
    background: white;
    border-radius: 20px;
    box-shadow: 0 20px 60px rgba(0,0,0,0.3);
    padding: 40px;
    animation: slideIn 0.5s ease-out;
}}

@keyframes slideIn {{
    from {{
        opacity: 0;
        transform: translateY(-30px);
    }}
    to {{
        opacity: 1;
        transform: translateY(0);
    }}
}}

h1 {{
    color: #333;
    text-align: center;
    margin-bottom: 10px;
    font-size: 2.2em;
}}

.subtitle {{
    text-align: center;
    color: #666;
    margin-bottom: 40px;
    font-size: 1.1em;
}}

ul {{
    list-style: none;
}}

li {{
    margin: 15px 0;
}}

li a {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    padding: 20px;
    background: linear-gradient(135deg, #f8f9ff 0%, #e8ecff 100%);
    border-radius: 12px;
    text-decoration: none;
    color: #333;
    font-weight: 600;
    transition: all 0.3s ease;
    box-shadow: 0 3px 10px rgba(0,0,0,0.1);
}}

li a:hover {{
    transform: translateX(10px);
    box-shadow: 0 5px 20px rgba(102, 126, 234, 0.4);
    background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
    color: white;
}}

.matricula {{
    font-size: 0.9em;
    opacity: 0.8;
}}
</style>
</head>
<body>
<div class="container">
<h1>📚 Relatórios Individuais</h1>
<p class="subtitle">POOI 4ºB - Clique em um nome para visualizar</p>
<ul>
"""

for index, linha in dados.iterrows():
    aluno = linha[col_aluno]
    codigo = linha[col_codigo]
    codigo_limpo = str(codigo).replace(",0", "").replace(" ", "_").replace("/", "_")
    nome_arquivo = codigo_limpo + ".html"
    html_index += f"<li><a href='pages/{nome_arquivo}'><span>👤 {aluno}</span><span class='matricula'>📋 {codigo}</span></a></li>\n"

html_index += """
</ul>
</div>
</body>
</html>
"""

caminho_index = os.path.join(PASTA_SAIDA, "index.html")
with open(caminho_index, "w", encoding="utf-8") as arq:
    arq.write(html_index)

print("\n======== GERAÇÃO CONCLUÍDA ========")
print(f"✅ Site gerado na pasta: {PASTA_SAIDA}/index.html")
print(f"✅ PDFs com PrettyTable gerados na pasta: {PASTA_SAIDA}/pdfs/")