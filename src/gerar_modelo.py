"""Gera o modelo Excel de preenchimento do GeraPeças (aba "Peças" + aba "Como preencher")."""
import sys
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

SAIDA = sys.argv[1] if len(sys.argv) > 1 else "modelo_pecas_GeraPecas.xlsx"
FUROS = ["Sem furo", "Canto sup. esq.", "Canto sup. dir.", "Canto inf. esq.", "Canto inf. dir.",
         "1 no centro", "2 laterais", "2 topo/base", "4 cantos", "Coordenada X/Y"]
TIPOS = ["Vazado", "Gravado", "Traço"]
OPC = " Vazio = usa a placa base do app."
# (cabeçalho, largura, texto?, explicação, exemplo, obrigatório)
COLS = [
    ("Quantidade", 11, False, "Quantas peças esta linha gera. O sequencial sobe 1 a cada peça.", "20", "Sim"),
    ("Texto fixo", 16, True, "Texto que sai igual em todas as peças da linha.", "024082-1", "Não"),
    ("Sequencial", 13, True, "Código da 1ª peça da linha; o último número sobe a cada peça (P-001, P-002…). "
                             "Vazio = continua de onde a linha de cima parou.", "P-001", "Não"),
    ("Largura (mm)", 13, False, "Largura da placa em milímetros." + OPC, "80", "Não"),
    ("Altura (mm)", 12, False, "Altura da placa em milímetros." + OPC, "40", "Não"),
    ("Raio do canto (mm)", 17, False, "Arredondamento dos cantos. 0 = canto reto (vivo)." + OPC, "3", "Não"),
    ("Furo Ø (mm)", 12, False, "Diâmetro do furo. 0 = sem furo." + OPC, "6", "Não"),
    ("Posição do furo", 19, False, "Escolha na lista: " + ", ".join(FUROS) + "." + OPC, "Canto sup. esq.", "Não"),
    ("Furo X (mm)", 12, False, "Medida X do furo (veja o desenho da placa base no app)." + OPC, "8", "Não"),
    ("Furo Y (mm)", 12, False, "Medida Y do furo (veja o desenho da placa base no app)." + OPC, "8", "Não"),
    ("Tipo de texto", 14, False, "Vazado = corte passante; Gravado = marca a superfície; Traço = gravação em traço simples." + OPC,
     "Vazado", "Não"),
]
EXEMPLOS = [
    [20, "024082-1", "P-001"],
    [10, "024083-1", None],
    [5, "024084-1", None, 100, 50, 5, 8, "4 cantos", 10, 10, "Gravado"],
]
AZUL, CINZA, BORDA = "0050C8", "F2F4F7", Side(style="thin", color="D0D5DD")
OPCIONAL = "667085"
N = 1000

wb = Workbook()
ws = wb.active
ws.title = "Peças"
for j, (cab, larg, txt, *_rest) in enumerate(COLS, start=1):
    c = ws.cell(row=1, column=j, value=cab)
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=AZUL if j <= 3 else OPCIONAL)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = Border(bottom=BORDA, right=BORDA)
    letra = c.column_letter
    ws.column_dimensions[letra].width = larg
    if txt:  # texto: preserva zeros à esquerda (024)
        for i in range(2, N + 2):
            ws.cell(row=i, column=j).number_format = "@"
ws.row_dimensions[1].height = 32
ws.freeze_panes = "A2"
for i, linha in enumerate(EXEMPLOS, start=2):
    for j, v in enumerate(linha, start=1):
        ws.cell(row=i, column=j, value=v)

def faixa(col):
    letra = ws.cell(row=1, column=col).column_letter
    return f"{letra}2:{letra}{N + 1}"

dv = DataValidation(type="list", formula1='"' + ",".join(FUROS) + '"', allow_blank=True,
                    errorTitle="Posição do furo", error="Escolha uma posição da lista.")
dv.add(faixa(8)); ws.add_data_validation(dv)
dv = DataValidation(type="list", formula1='"' + ",".join(TIPOS) + '"', allow_blank=True,
                    errorTitle="Tipo de texto", error="Escolha Vazado, Gravado ou Traço.")
dv.add(faixa(11)); ws.add_data_validation(dv)
dv = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                    errorTitle="Quantidade", error="Use um número inteiro (0, 1, 2…).")
dv.add(faixa(1)); ws.add_data_validation(dv)
dv = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True,
                    errorTitle="Medida", error="Use um número maior que zero, em mm.")
for col in (4, 5):
    dv.add(faixa(col))
ws.add_data_validation(dv)
dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                    errorTitle="Medida", error="Use um número maior ou igual a zero, em mm.")
for col in (6, 7, 9, 10):
    dv.add(faixa(col))
ws.add_data_validation(dv)

aj = wb.create_sheet("Como preencher")
aj["A1"] = "Modelo de preenchimento – GeraPeças"
aj["A1"].font = Font(bold=True, size=14)
aj["A2"] = ("Preencha a aba “Peças”, uma linha por tipo de peça. Depois, no GeraPeças, use “Abrir planilha” "
            "(aceita este .xlsx ou um .csv). Medidas sempre em milímetros.")
aj["A2"].alignment = Alignment(wrap_text=True, vertical="top")
aj.merge_cells("A2:D2")
aj.row_dimensions[2].height = 34
aj["A3"] = ("Texto na peça: Texto fixo + Sequencial, lado a lado (ex.: 024082-1 P-001, 024082-1 P-002…). "
            "Colunas azuis são o básico; as cinzas são opcionais: vazias, usam a placa base definida no app.")
aj.merge_cells("A3:D3")
aj["A3"].alignment = Alignment(wrap_text=True, vertical="top")
aj.row_dimensions[3].height = 34
for j, cab in enumerate(["Coluna", "O que colocar", "Exemplo", "Obrigatório"], start=1):
    c = aj.cell(row=5, column=j, value=cab)
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=AZUL)
for i, (cab, _l, _t, expl, ex, obr) in enumerate(COLS, start=6):
    for j, v in enumerate([cab, expl, ex, obr], start=1):
        c = aj.cell(row=i, column=j, value=v)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        c.border = Border(bottom=BORDA)
        if i % 2:
            c.fill = PatternFill("solid", fgColor=CINZA)
for letra, larg in zip("ABCD", (20, 70, 16, 12)):
    aj.column_dimensions[letra].width = larg
wb.save(SAIDA)
print("ok", SAIDA)
