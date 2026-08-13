"""
Gera dados 100% fictícios para o projeto Cashback (portfólio).

Cria:
  dados_exemplo/
  ├── verbas/                          <- selecionar como "Pasta do Arquivo Base"
  │   ├── base_template.xlsx
  │   └── relatorio_base.xlsx
  └── csv/                             <- configurar em ⚙️ Config como "Pasta dos CSVs"
      ├── faturamento até DD.MM.AAAA.csv
      └── devolucao até DD.MM.AAAA.csv
"""
import os
import csv
import random
import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

random.seed(7)

BASE_DIR = "dados_exemplo"
VERBAS_DIR = os.path.join(BASE_DIR, "verbas")
CSV_DIR = os.path.join(BASE_DIR, "csv")
os.makedirs(VERBAS_DIR, exist_ok=True)
os.makedirs(CSV_DIR, exist_ok=True)

# ---------------- Datas (mesma lógica do app) ----------------
hoje = datetime.date.today()
ultimo = hoje.replace(day=1) - datetime.timedelta(days=1)
DD_MM_YYYY = ultimo.strftime("%d.%m.%Y")
MESES = {1: "janeiro", 2: "fevereiro", 3: "março", 4: "abril", 5: "maio", 6: "junho",
         7: "julho", 8: "agosto", 9: "setembro", 10: "outubro", 11: "novembro", 12: "dezembro"}
MES_EXT = MESES[ultimo.month]
ANO = ultimo.year

def br(v):  # float -> "1.234,56"
    s = f"{v:,.2f}"
    return s.replace(",", "|").replace(".", ",").replace("|", ".")

# ---------------- Cabeçalhos ----------------
FAT_HEADERS = ["Filial", "Nota Fiscal", "Data Emissao", "Serie", "Tipo", "Modelo",
    "Chave NF", "Item", "Cod. Cliente", "Nome Cliente", "CFOP", "Cod. Produto",
    "Descricao Produto", "Qtde", "Unidade", "Valor Unitario", "Valor Total",
    "Desconto", "Frete", "Base ICMS", "Valor ICMS", "Base PIS", "Valor PIS",
    "Base COFINS", "Valor COFINS", "Cod. Representante", "Representante",
    "Regiao", "UF", "Municipio", "Canal", "Cond. Pagamento", "Data Vencimento",
    "Status", "Tipo Frete", "Transportadora", "Peso", "Volume", "Observacoes"]

DEV_HEADERS = ["Filial", "Num. Docto", "Data Devolucao", "Serie", "Tipo", "Motivo",
    "Chave NF Origem", "Item", "Cod. Cliente", "Nome Cliente", "CFOP", "Cod. Produto",
    "Descricao Produto", "Qtde", "Unidade", "Valor Unitario", "Devolucao Total",
    "Cod. Representante", "Representante", "UF", "Status", "Observacoes"]

assert len(FAT_HEADERS) == 39 and len(DEV_HEADERS) == 22

# ---------------- Clientes fictícios ----------------
CLIENTES = [
    dict(cod=101, nome="MERCADINHO ESTRELA",     cartao="CARTAO OURO",   rede=1, rep="rep.um@exemplo.com",   ger="ger.um@exemplo.com"),
    dict(cod=102, nome="BAZAR DA PRACA LTDA",    cartao="CARTAO OURO",   rede=1, rep="rep.um@exemplo.com",   ger="ger.um@exemplo.com"),
    dict(cod=201, nome="SUPERMERCADO HORIZONTE", cartao="CARTAO PRATA",  rede=2, rep="rep.dois@exemplo.com", ger="ger.dois@exemplo.com"),
    dict(cod=301, nome="PAPELARIA CENTRAL",      cartao="CARTAO BRONZE", rede=3, rep="rep.tres@exemplo.com", ger="ger.tres@exemplo.com"),
    dict(cod=302, nome="ARMAZEM DO VALE",        cartao="CARTAO BRONZE", rede=3, rep="rep.tres@exemplo.com", ger="ger.tres@exemplo.com"),
    dict(cod=401, nome="COMERCIAL SILVA",        cartao="CARTAO PRATA",  rede=2, rep="rep.dois@exemplo.com", ger="ger.dois@exemplo.com", pendente=True),
]
for c in CLIENTES:
    c["email"] = f"financeiro.cliente{c['cod']}@exemplo.com"
    c.setdefault("pendente", False)

# ---------------- Gera vendas/devoluções ----------------
fat_rows, dev_rows, vendas_det, dev_det, resumo_rows = [], [], [], [], []

for c in CLIENTES:
    tot_fat = tot_dev = 0.0
    n_notas = random.randint(2, 4)
    for i in range(n_notas):
        nota = random.randint(10000, 99999)
        valor = round(random.uniform(100, 900), 2)
        tot_fat += valor
        data_nf = (ultimo.replace(day=1) + datetime.timedelta(days=random.randint(0, 27))).strftime("%d/%m/%Y")
        rede = c["rede"] if i == 0 else ""
        fat_rows.append([
            "01", nota, data_nf, "1", "SAIDA", "55", f"CHAVE{nota}", 1, c["cod"], c["nome"],
            "5102", "P100", "PRODUTO DIVERSO", 1, "UN", br(valor), br(valor), br(0), br(0),
            br(valor), br(valor * 0.18), br(valor), br(valor * 0.0165), br(valor), br(valor * 0.076),
            c["cod"] * 10, c["rep"][:3].upper(), "SUL", "SP", "SAO PAULO", "ATACADO", "28D",
            data_nf, "LIBERADO", "CIF", "TRANSP EXEMPLO", 10, 1, ""])
        vendas_det.append([rede, c["cod"], c["nome"], nota, valor])
    for i in range(random.randint(1, 2)):
        docto = random.randint(5000, 9999)
        valor = round(random.uniform(50, 300), 2)
        tot_dev += valor
        data_dev = (ultimo.replace(day=1) + datetime.timedelta(days=random.randint(0, 27))).strftime("%d/%m/%Y")
        dev_rows.append([
            "01", docto, data_dev, "1", "ENTRADA", "DEVOLUCAO", f"CHAVE{docto}", 1, c["cod"], c["nome"],
            "1202", "P100", "PRODUTO DIVERSO", 1, "UN", br(valor), br(valor),
            c["cod"] * 10, c["rep"][:3].upper(), "SP", "LIBERADO", ""])
        dev_det.append([c["rede"], c["cod"], c["nome"], docto, valor])

    liq = round(tot_fat - tot_dev, 2)
    verba = 0.0 if c["pendente"] else round(liq * 0.05, 2)
    resumo_rows.append([
        c["cod"], c["nome"], c["cartao"], c["email"],
        "Cartão pendente" if c["pendente"] else "Cartão ok",
        round(tot_fat, 2), round(tot_dev, 2), liq, verba, c["rep"], c["ger"]])

# ---------------- Planilha base (base_template.xlsx) ----------------
wb = Workbook(); wb.remove(wb.active)
cinza = PatternFill("solid", start_color="D9D9D9")

def auto_largura(ws, colunas, minimo=8, maximo=40, extra=2):
    """Ajusta a largura da coluna pelo maior conteúdo."""
    for col in colunas:
        maior = 0
        for cel in ws[col]:
            if cel.value is not None:
                maior = max(maior, len(str(cel.value)))
        ws.column_dimensions[col].width = min(max(maior + extra, minimo), maximo)

ws = wb.create_sheet("Base faturamento"); ws.append(FAT_HEADERS)
ws = wb.create_sheet("Base Devolução");  ws.append(DEV_HEADERS)

# ----- Lista LM: cabeçalho "Cod Cliente" -----
ws = wb.create_sheet("Lista LM")
for col, v in enumerate(["Cod Cliente", "Cliente", "Programa", "Pct. Verba"], 2):
    cel = ws.cell(2, col, v)
    cel.font = Font(bold=True)
    cel.fill = cinza
for r, c in enumerate(CLIENTES, 3):
    ws.cell(r, 2, c["cod"]); ws.cell(r, 3, c["nome"])
    ws.cell(r, 4, "Loja Modelo"); ws.cell(r, 5, 0.05)
auto_largura(ws, ["B", "C", "D", "E"])

# Cabeçalhos da aba RESUMO
HDR_RESUMO = ["COD CLIENTE", "CLIENTE", "Nome Cartão", "E-mail Cliente", "Obs",
              "Valor Faturado", "Valor Devolvido", "Faturado (-) Devolução",
              "Valor Verba", "E-MAIL REP", "E-MAIL GR"]

# Cabeçalhos do TEMPLATE de relatório (7 colunas — alinhados com os dados gravados)
HDR_TEMPLATE = ["COD CLIENTE", "CLIENTE", "Nome Cartão", "Valor Faturado",
                "Valor Devolvido", "Faturado (-) Devolução", "Valor Verba"]

# ----- Resumo: coluna A fixa em 11,20; demais por conteúdo -----
ws = wb.create_sheet("Resumo")
ws["A1"] = f"RESUMO CASHBACK - {MES_EXT.upper()}/{ANO}"
ws["A1"].font = Font(bold=True, size=12)
ws.append([]); ws.append(HDR_RESUMO)
for cell in ws[3]: cell.font = Font(bold=True); cell.fill = cinza
for linha in resumo_rows: ws.append(linha)
ws.column_dimensions["A"].width = 11.20
auto_largura(ws, ["B", "C", "D", "E", "F", "G", "H", "I", "J", "K"])

# ----- Detalhe E-mail: vendas A1:E | devoluções G1:K -----
ws = wb.create_sheet("Detalhe E-mail")
heads_v = ["Cód. Rede", "Cod. Cliente", "Nome Cliente", "Nota Fiscal", "Soma Valor Total"]
heads_d = ["Cód. Rede", "Cod. Cliente", "Nome Cliente", "Num. Docto", "Devolução Total"]
for col, v in enumerate(heads_v, 1):
    cel = ws.cell(1, col, v); cel.font = Font(bold=True); cel.fill = cinza
for col, v in enumerate(heads_d, 7):
    cel = ws.cell(1, col, v); cel.font = Font(bold=True); cel.fill = cinza

for r, linha in enumerate(vendas_det, 2):
    for col, v in enumerate(linha, 1): ws.cell(r, col, v)
for r, linha in enumerate(dev_det, 2):
    for col, v in enumerate(linha, 7): ws.cell(r, col, v)
auto_largura(ws, ["A", "B", "C", "D", "E", "G", "H", "I", "J", "K"])

wb.save(os.path.join(VERBAS_DIR, "base_template.xlsx"))

# ---------------- Template de relatório (relatorio_base.xlsx) ----------------
wt = Workbook(); ws = wt.active; ws.title = "Relatorio"
ws.merge_cells("B1:H1")
ws["B1"] = "CASHBACK - EXTRATO DE VERBA"
ws["B1"].font = Font(bold=True, size=14, color="FFFFFF")
ws["B1"].fill = PatternFill("solid", start_color="C00000")
ws["B1"].alignment = Alignment(horizontal="center")

HDR_TEMPLATE = ["COD CLIENTE", "CLIENTE", "Nome Cartão", "Valor Faturado",
                "Valor Devolvido", "Faturado (-) Devolução", "Valor Verba"]
for col, v in enumerate(HDR_TEMPLATE, 2):
    cel = ws.cell(2, col, v)
    cel.font = Font(bold=True); cel.fill = cinza
wt.save(os.path.join(VERBAS_DIR, "relatorio_base.xlsx"))

# ---------------- CSVs ----------------
with open(os.path.join(CSV_DIR, f"faturamento até {DD_MM_YYYY}.csv"), "w", encoding="latin-1", newline="") as f:
    w = csv.writer(f, delimiter=";"); w.writerow(FAT_HEADERS); w.writerows(fat_rows)

with open(os.path.join(CSV_DIR, f"devolucao até {DD_MM_YYYY}.csv"), "w", encoding="latin-1", newline="") as f:
    w = csv.writer(f, delimiter=";"); w.writerow(DEV_HEADERS); w.writerows(dev_rows)

print("✅ Dados fictícios gerados:")
print(f"   Base: {VERBAS_DIR}")
print(f"   CSVs: {CSV_DIR}")
print("\nNo app:")
print(f"  📂 selecione 'dados_exemplo/verbas' como Pasta do Arquivo Base")
print(f"  ⚙️ Config > Pasta dos CSVs  -> 'dados_exemplo/csv'")