from docx import Document
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# Função para aplicar bordas à tabela
def set_table_borders(table):
    tbl = table._element
    tblPr = tbl.tblPr
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.append(tblPr)

    tblBorders = tblPr.find(qn("w:tblBorders"))
    if tblBorders is None:
        tblBorders = OxmlElement("w:tblBorders")
        tblPr.append(tblBorders)

    for border_name in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        border = tblBorders.find(qn(f"w:{border_name}"))
        if border is None:
            border = OxmlElement(f"w:{border_name}")
            tblBorders.append(border)
        border.set(qn("w:val"), "single")
        border.set(qn("w:sz"), "8")        # espessura da linha
        border.set(qn("w:space"), "0")
        border.set(qn("w:color"), "000000")  # cor preta

# Lista de dados conforme a imagem
dados = [
["18", "XAVIER", ""],
["23", "LARYSSA GUEDES", ""],
["94", "VASCONCELOS", ""],
["166", "GUERRA", ""],
["251", "TEIXEIRA MELO", ""],
["342", "CAVALCANTE", ""],
["428", "NÓBREGA", ""],
["526", "ALMEIDA XAVIER", ""],
["626", "F.SANTOS", ""],
["718", "ANDRE SANTOS", ""],
["757", "SOLANGE", ""],
["892", "EZEQUIEL BARROS", ""],
["970", "ALVES FEITOSA", ""],
["1061", "EVERTON SILVA", ""],
["1142", "CHAGAS", ""],
["1219", "SILVA ALVES", ""],
["1256", "BRUNA EVARISTO", ""],
["1304", "KEVIN LYRA", ""],
["1366", "MAURICIO", ""],
["1423", "SIDNEY", ""],
["1482", "FRANCISCO TAVARES", ""],
["1537", "VITTOR SILVEIRA", ""],
["1597", "GABRIELA NASCIMENTO", ""],
["1603", "KAIO VINICIUS", ""],
["1656", "DELGADO FÉLIX", ""],
["1709", "JEDAÍAS", ""],
["1769", "SOBREIRA", ""],
["1829", "VIEIRA NUNES", ""],
["1880", "JOCIEL", ""],
["1931", "SILVA GUIMARÃES", ""],
["1999", "RAQUEL", ""],
["2001", "W.SILVA", ""],
["2059", "RODRIGO LUIZ", ""],
["2120", "FARIAS SOUZA", ""],
["2177", "KLEBER", ""],
["2238", "NAURI", ""],
]

# Criar documento
doc = Document()

# Cabeçalho (centralizado e em negrito)
for linha in [
    "CURSO DE FORMAÇÃO E HABILITAÇÃO DE PRAÇAS",
    "CFHP/PM 2025",
    "30° TURMA – 3ª CIA",
    "DATA: ___/___/_____   HORA: _______________",
    "XERIFE:______________________________________________________________",
    "ATIVIDADE:___________________________________________________________",
]:
    p = doc.add_paragraph(linha)
    p.alignment = 1  # Centralizado
    run = p.runs[0]
    run.font.size = Pt(12)
    run.font.bold = True

doc.add_paragraph("")

# Criar tabela
headers = ["Nº", "NOME DE GUERRA", "DESTINO / OBS"]
table = doc.add_table(rows=1, cols=len(headers))
hdr_cells = table.rows[0].cells

for i, h in enumerate(headers):
    run = hdr_cells[i].paragraphs[0].add_run(h)
    run.font.bold = True
    run.font.size = Pt(11)

# Preencher com os dados
for linha in dados:
    row_cells = table.add_row().cells
    for i, valor in enumerate(linha):
        run = row_cells[i].paragraphs[0].add_run(valor)
        run.font.size = Pt(11)

# Aplicar bordas
set_table_borders(table)

# Rodapé (centralizado e em negrito)
for texto in ["EFETIVO", "ALTERAÇÕES", "EM FORMA"]:
    p = doc.add_paragraph(texto)
    p.alignment = 1
    run = p.runs[0]
    run.font.bold = True
    run.font.size = Pt(12)

# Salvar documento
doc.save("lista_cfpm_formatada.docx")
print("Arquivo gerado: lista_cfpm_formatada.docx")
