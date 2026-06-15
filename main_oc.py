import os
import tabula
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font

def get_val(row, idx):
    return row.iloc[idx] if idx < len(row) else None

def parse_split_values(valor):
    """Extrai dois valores numéricos de uma célula combinada como '13,540566 75'"""
    if pd.isna(valor):
        return None, None
    
    valor_str = str(valor).strip()
    partes = valor_str.split()
    
    if len(partes) >= 2:
        try:
            val1 = float(partes[0].replace(',', '.'))
            val2 = float(partes[1].replace(',', '.')) if partes[1] else None
            return val1, val2
        except:
            return valor, None
    
    return valor, None

# ================= CONFIGURAÇÕES =================
PASTA_PDFS = "oc"
ARQUIVO_SAIDA = "saida_final_oc.xlsx"

# Colunas finais (planas)
COLUNAS = [
    "origem_pdf", "codigo", "descricao", "cod_fab", "emb", "un",
    "qt_pedida", "qt_entrega", "p_compra", "master", "palete",
    "custo_liq", "perc_frete", "perc_ipi", "perc_st", "desp_selo",
    "preco_merc", "perc_icms",
    "custos_adic_frete", "custos_adic_desp",
    "bonif_valor_perc_merc", "bonif_valor_merc",
]

# ================= EXTRAÇÃO =================
linhas = []

for arquivo in os.listdir(PASTA_PDFS):
    if not arquivo.lower().endswith(".pdf"):
        continue

    caminho = os.path.join(PASTA_PDFS, arquivo)

    tabelas = tabula.read_pdf(
        caminho,
        pages="all",
        stream=True,
        multiple_tables=True
    )

    for df in tabelas:
        df = df.dropna(how="all")

        if df.shape[1] < 10:
            continue

        for _, r in df.iterrows():
            primeira_coluna = str(r.iloc[0])

            # regra segura: linha de item começa com código numérico
            if not primeira_coluna[:4].isdigit():
                continue

            # Extrair código e descrição: "CODIGO DESCRICAO [COD_FAB]"
            # Algumas tabelas colocam cod_fab no final da primeira coluna
            partes = primeira_coluna.split()
            codigo = partes[0]
            
            # Procurar cod_fab no índice 1 da linha
            cod_fab_from_idx = get_val(r, 1)
            
            # Se cod_fab não está no índice 1, pode estar no final da primeira coluna
            if pd.isna(cod_fab_from_idx) or cod_fab_from_idx == 'nan':
                # Tentar extrair do final da primeira coluna (último token que é numérico)
                cod_fab = None
                for token in reversed(partes):
                    if token.isdigit():
                        cod_fab = token
                        break
            else:
                cod_fab = cod_fab_from_idx
            
            # Descrição é tudo entre o código e o cod_fab
            descricao = ""
            if len(partes) > 1:
                # Se cod_fab estava no final, descrição é tudo do meio
                if pd.isna(cod_fab_from_idx) or cod_fab_from_idx == 'nan':
                    # Achar o último token numérico (cod_fab) e tudo antes é descrição
                    last_numeric_idx = -1
                    for i in range(len(partes)-1, -1, -1):
                        if partes[i].isdigit():
                            last_numeric_idx = i
                            break
                    if last_numeric_idx > 0:
                        descricao = " ".join(partes[1:last_numeric_idx])
                    else:
                        descricao = " ".join(partes[1:])
                else:
                    # cod_fab estava no índice 1, descrição é tudo do resto
                    descricao = " ".join(partes[1:])
            emb_un = str(get_val(r, 2)) if get_val(r, 2) is not None else ""
            emb_parts = emb_un.split()
            emb = emb_parts[0] if len(emb_parts) > 0 else None
            un = emb_parts[1] if len(emb_parts) > 1 else None

            # qt_pedida está no índice 3, qt_entrega no 4
            qt_pedida = get_val(r, 3)
            qt_entrega = get_val(r, 4)

            # P.Compra e Master estão combinados no índice 5
            p_compra, master = parse_split_values(get_val(r, 5))

            # Palete no índice 6
            palete = get_val(r, 6)

            # Custo Liq e %Frete combinados no índice 7
            custo_liq, perc_frete = parse_split_values(get_val(r, 7))

            # %ST e Desp(Selo) combinados no índice 9
            perc_st, desp_selo = parse_split_values(get_val(r, 9))

            # Bonificação pode vir combinada na última coluna (índice 13) como '0,00 0,00'
            bonif_perc, bonif_merc = parse_split_values(get_val(r, 13))
            # fallback para índices antigos caso não exista
            if bonif_perc is None and bonif_merc is None:
                bonif_perc = get_val(r, 15)
                bonif_merc = get_val(r, 16)

            linha = {
                "origem_pdf": arquivo,
                "codigo": codigo,
                "descricao": descricao,
                "cod_fab": cod_fab,
                "emb": emb,
                "un": un,
                "qt_pedida": qt_pedida,
                "qt_entrega": qt_entrega,
                "p_compra": p_compra,
                "master": master,
                "palete": palete,
                "custo_liq": custo_liq,
                "perc_frete": perc_frete,
                "perc_ipi": get_val(r, 8),
                "perc_st": perc_st,
                "desp_selo": desp_selo,
                "preco_merc": get_val(r, 10),
                "perc_icms": get_val(r, 11),
                "custos_adic_frete": get_val(r, 12),
                "custos_adic_desp": get_val(r, 13),
                "bonif_valor_perc_merc": bonif_perc,
                "bonif_valor_merc": bonif_merc,
            }

            linhas.append(linha)

# ================= DATAFRAME =================
df_final = pd.DataFrame(linhas, columns=COLUNAS)

# ================= EXPORTAÇÃO =================
df_final.to_excel(
    ARQUIVO_SAIDA,
    index=False,
    header=False,
    startrow=2
)

# ================= FORMATAÇÃO EXCEL =================
wb = load_workbook(ARQUIVO_SAIDA)
ws = wb.active

# Cabeçalho agrupado
ws.merge_cells("A1:R1")
ws.merge_cells("S1:T1")
ws.merge_cells("U1:V1")

ws["A1"] = "Outras"
ws["S1"] = "Perc Custos Adic."
ws["U1"] = "Bonificação"

# Cabeçalho normal (linha 2)
for col_idx, col_nome in enumerate(COLUNAS, start=1):
    ws.cell(row=2, column=col_idx, value=col_nome)

# Centralização
for row in ws.iter_rows(min_row=1, max_row=2):
    for cell in row:
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.font = Font(bold=True)

# Salvar
wb.save(ARQUIVO_SAIDA)

print(f"✓ Extraído {len(linhas)} linhas de {len(os.listdir(PASTA_PDFS))} arquivos")
print(f"✓ Salvo em: {ARQUIVO_SAIDA}")