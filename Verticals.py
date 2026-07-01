"""
compilar_planilhas.py
---------------------
- Remove as linhas 1 a 14 (cabeçalho) de cada planilha
- Remove a coluna A e C
- Remove linhas de "Total"
- Garante Partner Code com 10 dígitos
- Compila todas as planilhas em um único arquivo Excel
"""

from pathlib import Path
import pandas as pd
import sys
import warnings
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# ─── CONFIGURAÇÃO ─────────────────────────────────────────
PASTA_ENTRADA = Path(r"C:\\Users\\mia.visantos\\Downloads\\Verticals\\V3")
ARQUIVO_SAIDA = "consolidado.xlsx"
LINHAS_CABECALHO = 14
FORMATOS = ["*.xlsx", "*.xls"]
COLUNAS_REMOVER = [0, 2]  # A e C (0-based index)
# ──────────────────────────────────────────────────────────

def processar_arquivo(caminho: Path) -> pd.DataFrame | None:
    try:
        # Read the Excel file, skipping the header rows
        df = pd.read_excel(
            caminho,
            skiprows=LINHAS_CABECALHO,
            header=0,
        )

        # Ensure "Partner Code" exists before processing
        if "Partner Code" in df.columns:
            df["Partner Code"] = df["Partner Code"].apply(
                lambda x: str(x).split(".")[0].zfill(10) if pd.notna(x) else ""
            )

        # Remove rows containing "Total" (case-insensitive)
        df = df[
            ~df.astype(str).apply(
                lambda row: row.str.contains("Total", case=False, na=False).any(),
                axis=1
            )
        ]

        # Remove columns A and C (0-based index)
        cols_to_drop = [df.columns[i] for i in COLUNAS_REMOVER if i < len(df.columns)]
        df = df.drop(columns=cols_to_drop, errors="ignore")

        # Add tracking column
        df.insert(0, "arquivo_origem", caminho.name)

        return df if not df.empty else None

    except Exception as e:
        print(f"  [ERRO] {caminho.name}: {e}")
        return None

def main():
    # Find all Excel files in the input folder
    arquivos = []
    for fmt in FORMATOS:
        arquivos.extend(PASTA_ENTRADA.glob(fmt))

    # Filter out the output file and temporary files
    arquivos = sorted([
        a for a in arquivos
        if a.name != ARQUIVO_SAIDA and not a.name.startswith("~$")
    ])

    if not arquivos:
        print(f"Nenhum arquivo encontrado em: {PASTA_ENTRADA.resolve()}")
        sys.exit(1)

    print(f"Encontrados {len(arquivos)} arquivo(s). Processando...\n")

    dfs = []
    erros = 0

    for i, arq in enumerate(arquivos, 1):
        print(f"  [{i}/{len(arquivos)}] {arq.name}")
        df = processar_arquivo(arq)
        if df is not None:
            dfs.append(df)
        else:
            erros += 1

    if not dfs:
        print("\nNenhum arquivo foi processado com sucesso.")
        sys.exit(1)

    print(f"\nCompilando {len(dfs)} arquivo(s)...")
    consolidado = pd.concat(dfs, ignore_index=True)

    # Save the consolidated file
    saida = PASTA_ENTRADA / ARQUIVO_SAIDA
    consolidado.to_excel(saida, index=False)

    print(f"\n✓ Concluído!")
    print(f"  Arquivos processados : {len(dfs)}")
    if erros:
        print(f"  Erros               : {erros}")
    print(f"  Linhas no consolidado: {len(consolidado):,}")
    print(f"  Arquivo salvo em     : {saida.resolve()}")

if __name__ == "__main__":
    main()
