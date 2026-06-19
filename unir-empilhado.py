import pandas as pd
import os
from glob import glob
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import logging

# Pasta de entrada
PASTA = "empilhado"

# Arquivos de saída
ARQUIVO_SAIDA = os.path.join(PASTA, "empilhado-unidos.xlsx")
ARQUIVO_LOG = os.path.join(PASTA, "empilhado-erros.log")

# Configuração do log
logging.basicConfig(
    filename=ARQUIVO_LOG,
    level=logging.ERROR,
    format="%(asctime)s - %(levelname)s - %(message)s",
    encoding="utf-8"
)

dfs = []

# Busca XLS e XLSX
arquivos = (
    glob(os.path.join(PASTA, "*.xls")) +
    glob(os.path.join(PASTA, "*.xlsx"))
)

for arquivo in arquivos:

    nome_arquivo = os.path.basename(arquivo)

    # Ignora arquivo de saída
    if nome_arquivo.lower() == "empilhado-unidos.xlsx":
        continue

    try:
        df = pd.read_excel(
            arquivo,
            dtype=object
        )

        # Adiciona origem
        df["origem"] = nome_arquivo

        dfs.append(df)

        print(f"OK: {nome_arquivo}")

    except Exception as e:
        msg = f"Erro ao processar {nome_arquivo}: {str(e)}"
        print(msg)
        logging.error(msg)

if not dfs:
    print("Nenhuma planilha válida encontrada.")
    exit()

# Junta tudo
df_final = pd.concat(dfs, ignore_index=True)

# Salva Excel
df_final.to_excel(
    ARQUIVO_SAIDA,
    index=False,
    engine="openpyxl"
)

# Ajuste automático da largura das colunas
try:
    wb = load_workbook(ARQUIVO_SAIDA)
    ws = wb.active

    for coluna in ws.columns:
        tamanho_max = 0
        letra = get_column_letter(coluna[0].column)

        for celula in coluna:
            try:
                valor = str(celula.value)
                if len(valor) > tamanho_max:
                    tamanho_max = len(valor)
            except:
                pass

        ws.column_dimensions[letra].width = min(tamanho_max + 3, 60)

    wb.save(ARQUIVO_SAIDA)

except Exception as e:
    logging.error(f"Erro ao ajustar larguras: {e}")

print("\nProcessamento concluído.")
print(f"Arquivo gerado: {ARQUIVO_SAIDA}")
print(f"Log de erros: {ARQUIVO_LOG}")
print(f"Total de linhas: {len(df_final)}")
