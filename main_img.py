import os
import re
import tabula
import pandas as pd

# Configurações
PASTA_PDFS = "img"
ARQUIVO_SAIDA = "saida_final_img.xlsx"

# Colunas padrão esperadas nos PDFs
EXPECTED_COLS = ['Produto', 'Emb.', 'Qtde', 'Unitário', 'Total', 'IPI', 'ICMS Ret', 'Unit.Imp.', 'Tot.c/Imp.']

def normalize_col_name(name):
    """Normaliza nomes de colunas para comparação."""
    name_lower = str(name).lower()
    name_norm = name_lower.replace('á', 'a').replace('â', 'a').replace('ã', 'a').replace('à', 'a')
    name_norm = name_norm.replace('é', 'e').replace('ê', 'e').replace('ó', 'o').replace('õ', 'o')
    name_norm = name_norm.replace('ç', 'c').replace('ú', 'u').replace('í', 'i')
    return name_norm

EXPECTED_COLS_NORMALIZED = [normalize_col_name(c) for c in EXPECTED_COLS]


def extract_tables(caminho: str):
    """Tenta extrair todas as tabelas do PDF."""
    try:
        dfs = tabula.read_pdf(caminho, pages="all", multiple_tables=True, stream=True)
        if not dfs or all(df is None or df.empty for df in dfs):
            dfs = tabula.read_pdf(caminho, pages="all", multiple_tables=True, lattice=True)
        return [df for df in dfs if df is not None]
    except Exception:
        try:
            return tabula.read_pdf(caminho, pages="all", multiple_tables=True, lattice=True) or []
        except Exception:
            return []


def is_summary_row(row: pd.Series) -> bool:
    """Detecta linhas de resumo."""
    text = " ".join([str(v).lower() for v in row.values if pd.notna(v)])
    keywords = ['peso', 'cubagem', 'valor', 'total', 'frete', 'subtotal', 'volume', 
                'ipi', 'suframa', 'ordem de compra']
    return any(k in text for k in keywords)


def find_header_row(df):
    """Tenta encontrar a linha que contém o cabeçalho."""
    for idx, row in df.iterrows():
        text = " ".join([str(v) for v in row.values if pd.notna(v)]).lower()
        if any(col.lower() in text for col in EXPECTED_COLS):
            return idx
    return 0


def normalize_table(df, arquivo):
    """Normaliza uma tabela extraída mantendo apenas colunas padrão."""
    df = df.dropna(axis=0, how='all').dropna(axis=1, how='all')
    if df.empty or len(df) < 2:
        return None
    
    df = df.reset_index(drop=True)
    
    # tabula já extrai com cabeçalho na primeira linha
    # Remover linhas de resumo antes de converter
    df = df[~df.apply(is_summary_row, axis=1)]
    
    if df.empty:
        return None
    
    # Manter apenas colunas relevantes pelos nomes (usando os que foram extraídos)
    cols_to_keep = []
    matches_map = {}
    for col in df.columns:
        col_norm = normalize_col_name(str(col))
        # procurar se o nome contém algum dos nomes esperados (ex: 'total ipi')
        matches = [exp for exp in EXPECTED_COLS_NORMALIZED if exp in col_norm]
        if matches:
            cols_to_keep.append(col)
            matches_map[col] = matches

    # Se não encontrou colunas padrão, não é tabela válida
    if not cols_to_keep:
        return None

    # Trabalhar apenas com as colunas encontradas
    df = df[cols_to_keep].copy()

    # Para cada coluna que contém múltiplos campos (ex: 'total ipi'), tentar dividir em colunas separadas
    for col, matches in matches_map.items():
        if len(matches) == 1:
            # renomear coluna simples
            matched = matches[0]
            target = EXPECTED_COLS[EXPECTED_COLS_NORMALIZED.index(matched)]
            df = df.rename(columns={col: target})
        else:
            # ordenar matches pela ocorrência no nome da coluna
            col_norm = normalize_col_name(str(col))
            ordered = sorted(matches, key=lambda m: col_norm.index(m))
            # extrair até duas valores numéricos separados por espaço (ex: '23.503,90 0,00')
            import re as _re
            def split_numbers(val):
                if pd.isna(val):
                    return [None] * len(ordered)
                s = str(val).strip()
                m = _re.findall(r"[0-9\.\,]+", s)
                if not m:
                    return [s] + [None] * (len(ordered)-1)
                # ajustar número de partes
                parts = m[:len(ordered)] + [None] * max(0, len(ordered)-len(m))
                return parts

            parts_df = df[col].apply(lambda v: pd.Series(split_numbers(v)))
            for i, match in enumerate(ordered):
                target = EXPECTED_COLS[EXPECTED_COLS_NORMALIZED.index(match)]
                df[target] = parts_df[i]
            # remover a coluna original
            df = df.drop(columns=[col])
    
    # Remover colunas duplicadas (mesmo nome)
    df = df.loc[:, ~df.columns.duplicated()]
    
    # Remover linhas com todos os valores NaN
    df = df.dropna(how='all')
    
    if df.empty:
        return None
    
    # Inserir origem_pdf como primeira coluna
    df.insert(0, 'origem_pdf', arquivo)
    
    return df


def compile_pdfs(pasta: str, arquivo_saida: str):
    pdf_files = [f for f in os.listdir(pasta) if f.lower().endswith('.pdf')]
    
    all_dfs = []
    
    for arquivo in sorted(pdf_files):
        caminho = os.path.join(pasta, arquivo)
        print(f"Lendo: {arquivo}")
        try:
            tabelas = extract_tables(caminho)
            for df in tabelas:
                df_norm = normalize_table(df, arquivo)
                if df_norm is not None:
                    all_dfs.append(df_norm)
        except Exception as e:
            print(f"  Erro: {e}")
    
    if not all_dfs:
        print("Nenhuma tabela extraída!")
        return
    
    # Concatenar com sort=False para evitar erros de índice duplicado
    combined = pd.concat(all_dfs, ignore_index=True, sort=False)
    
    # Remover colunas completamente vazias
    combined = combined.dropna(axis=1, how='all')
    
    # Remover apenas linhas completamente vazias (manter linhas com Código/Descrição mesmo que outras colunas estejam vazias)
    combined = combined.dropna(how='all')
    
    # Separar código e descrição de "Produto" se estiver presente
    if 'Produto' in combined.columns:
        def split_codigo_desc(val):
            if pd.isna(val):
                return None, None
            text = str(val).strip()
            match = re.match(r'^(\d+)\s+(.+)$', text)
            if match:
                return match.group(1), match.group(2)
            return None, text
        
        combined[['Código', 'Descrição']] = combined['Produto'].apply(
            lambda x: pd.Series(split_codigo_desc(x))
        )
        combined = combined.drop(columns=['Produto'])
        
        # Reordenar para origem_pdf, Código, Descrição, resto
        cols = combined.columns.tolist()
        first_cols = ['origem_pdf', 'Código', 'Descrição']
        first_cols = [c for c in first_cols if c in cols]
        rest_cols = [c for c in cols if c not in first_cols]
        combined = combined[first_cols + rest_cols]
    
    # Corrigir casos onde 'Unitário' contém dois valores concatenados e 'Total' está vazio
    if 'Unit�rio' in combined.columns or 'Unitário' in combined.columns:
        # lidar com possíveis variantes de nome da coluna
        unit_col = 'Unitário' if 'Unitário' in combined.columns else 'Unit�rio'
        # usar colunas auxiliares se existirem
        has_unitimp = 'Unit.Imp.' in combined.columns
        has_totc = 'Tot.c/Imp.' in combined.columns
        for idx in combined.index:
            total_is_na = pd.isna(combined.at[idx, 'Total']) if 'Total' in combined.columns else True
            unit_val = combined.at[idx, unit_col]
            if total_is_na and pd.notna(unit_val):
                # preferir valores já parseados em Unit.Imp. / Tot.c/Imp. quando disponíveis
                if has_unitimp and has_totc and pd.notna(combined.at[idx, 'Unit.Imp.']) and pd.notna(combined.at[idx, 'Tot.c/Imp.']):
                    combined.at[idx, unit_col] = combined.at[idx, 'Unit.Imp.']
                    combined.at[idx, 'Total'] = combined.at[idx, 'Tot.c/Imp.']
                    continue
                # extrair números da string concatenada
                parts = re.findall(r"[0-9\.\,]+", str(unit_val))
                if len(parts) >= 2:
                    combined.at[idx, unit_col] = parts[0]
                    combined.at[idx, 'Total'] = parts[1]

    # Salvar
    with pd.ExcelWriter(arquivo_saida, engine='openpyxl') as writer:
        combined.to_excel(writer, sheet_name='Combined', index=False)
    
    print(f"\n✓ Salvo em: {arquivo_saida}")
    print(f"  - Arquivos processados: {len(pdf_files)}")
    print(f"  - Linhas extraídas: {len(combined)}")
    print(f"  - Colunas: {len(combined.columns)}")
    print(f"  - Nomes das colunas: {combined.columns.tolist()}")


if __name__ == '__main__':
    compile_pdfs(PASTA_PDFS, ARQUIVO_SAIDA)

