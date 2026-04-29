import pandas as pd
from pathlib import Path

PASTA = Path(r"C:\Users\luanm\OneDrive\Desktop\INPI\2026.04.11. Base de Dados Abertos - INPI")
ARQUIVO_SAIDA = PASTA / "relatorio_completude_csv.xlsx"


def ler_csv_inteligente(caminho_arquivo):
    encodings = ["utf-8", "utf-8-sig", "latin1", "cp1252"]
    separadores = [",", ";", "\t", "|"]

    for encoding in encodings:
        for sep in separadores:
            try:
                df = pd.read_csv(
                    caminho_arquivo,
                    encoding=encoding,
                    sep=sep,
                    engine="python",
                    on_bad_lines="skip"
                )

                if df.shape[1] >= 1:
                    return df, encoding, sep

            except Exception:
                continue

    raise ValueError(f"Não foi possível ler o arquivo: {caminho_arquivo.name}")


def analisar_csv(caminho_arquivo):
    df, encoding_usado, separador_usado = ler_csv_inteligente(caminho_arquivo)

    qtd_registros = df.shape[0]
    qtd_atributos = df.shape[1]

    total_celulas = qtd_registros * qtd_atributos
    total_preenchidas = df.notnull().sum().sum()

    completude_geral = round((total_preenchidas / total_celulas) * 100, 2) if total_celulas > 0 else 0.0

    resumo_arquivo = pd.DataFrame([{
        "arquivo": caminho_arquivo.name,
        "encoding": encoding_usado,
        "separador": repr(separador_usado),
        "quantidade_registros": qtd_registros,
        "quantidade_atributos": qtd_atributos,
        "total_celulas": total_celulas,
        "dados_nao_nulos": total_preenchidas,
        "completude_percentual": completude_geral
    }])

    completude_atributos = pd.DataFrame({
        "arquivo": caminho_arquivo.name,
        "atributo": df.columns,
        "quantidade_registros": qtd_registros,
        "dados_nao_nulos": df.notnull().sum().values
    })

    if qtd_registros > 0:
        completude_atributos["completude_percentual"] = (
            (completude_atributos["dados_nao_nulos"] / qtd_registros) * 100
        ).round(2)
    else:
        completude_atributos["completude_percentual"] = 0.0

    return resumo_arquivo, completude_atributos


def main():
    arquivos_csv = list(PASTA.glob("*.csv"))

    if not arquivos_csv:
        print("Nenhum arquivo CSV encontrado na pasta.")
        return

    lista_resumo = []
    lista_completude = []
    lista_erros = []

    for arquivo in arquivos_csv:
        print(f"Analisando: {arquivo.name}")
        try:
            resumo_arquivo, completude_atributos = analisar_csv(arquivo)
            lista_resumo.append(resumo_arquivo)
            lista_completude.append(completude_atributos)
        except Exception as e:
            print(f"Erro ao analisar {arquivo.name}: {e}")
            lista_erros.append({
                "arquivo": arquivo.name,
                "erro": str(e)
            })

    df_resumo_final = pd.concat(lista_resumo, ignore_index=True) if lista_resumo else pd.DataFrame()
    df_completude_final = pd.concat(lista_completude, ignore_index=True) if lista_completude else pd.DataFrame()
    df_erros_final = pd.DataFrame(lista_erros)

    with pd.ExcelWriter(ARQUIVO_SAIDA, engine="openpyxl") as writer:
        df_resumo_final.to_excel(writer, sheet_name="Resumo_Arquivos", index=False)
        df_completude_final.to_excel(writer, sheet_name="Completude_Atributos", index=False)
        df_erros_final.to_excel(writer, sheet_name="Erros", index=False)

    print(f"\nRelatório salvo em: {ARQUIVO_SAIDA}")


if __name__ == "__main__":
    main()