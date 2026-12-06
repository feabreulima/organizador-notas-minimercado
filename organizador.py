from datetime import datetime
import pandas as pd


def limpar_data(texto_data: str) -> str:
    """Padroniza datas de formatos mistos para DD/MM/AAAA."""
    if pd.isna(texto_data) or not str(texto_data).strip():
        return "DATA_INVALIDA"

    texto = str(texto_data).strip()
    formatos = ["%d/%m/%Y", "%Y-%m-%d", "%d-%m-%y", "%d-%m-%Y", "%d/%m/%y"]

    for fmt in formatos:
        try:
            return datetime.strptime(texto, fmt).strftime("%d/%m/%Y")
        except ValueError:
            continue
    return "DATA_INVALIDA"


def limpar_valor(valor: str) -> float:
    """Converte valores monetários sujos (ex: 'R$ 1.850,90' ou '199.90') para float."""
    if pd.isna(valor):
        return 0.0

    texto = str(valor).replace("R$", "").strip()
    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")
    return round(float(texto), 2)


def categorizar_despesa(fornecedor: str, descricao: str) -> str:
    """Classifica o gasto com base em palavras-chave da operação de minimercado."""
    texto = f"{fornecedor} {descricao}".lower()

    regras = {
        "Estoque / Mercadorias": ["ambev", "pepsico", "bebida", "snack", "reposicao"],
        "Energia e Conectividade": ["enel", "energia", "vivo", "internet", "fibra"],
        "Meios de Pagamento / Tech": ["stone", "pix", "totem", "maquininha", "software"],
        "Manutenção e Infraestrutura": ["refrigera", "freezer", "manutencao"],
        "Tributos e Taxas": ["prefeitura", "iss", "imposto", "das", "tributo"],
    }

    for categoria, palavras in regras.items():
        if any(palavra in texto for palavra in palavras):
            return categoria
    return "Outros (Revisar)"


def gerar_auditoria(row: pd.Series) -> str:
    """Sinaliza inconsistências para revisão humana rápida."""
    pendencias = []
    if row["nota_duplicada"]:
        pendencias.append("NF duplicada")
    if not str(row["cnpj"]).strip():
        pendencias.append("Sem CNPJ")
    if row["categoria"] == "Outros (Revisar)":
        pendencias.append("Categorização pendente")
    return ", ".join(pendencias) if pendencias else "OK"


def main():
    df = pd.read_csv("notas_brutas.csv", sep=";", dtype=str).fillna("")

    # 1. Limpeza e padronização
    df["fornecedor"] = df["fornecedor"].str.strip().str.title()
    df["descricao"] = df["descricao"].str.strip()
    df["data_padronizada"] = df["data"].apply(limpar_data)
    df["valor_limpo"] = df["valor"].apply(limpar_valor)

    # 2. Categorização
    df["categoria"] = df.apply(
        lambda r: categorizar_despesa(r["fornecedor"], r["descricao"]), axis=1
    )

    # 3. Detecção de anomalias (auditoria)
    df["nota_duplicada"] = df.duplicated(subset=["numero_nf"], keep=False) & (
        df["numero_nf"].str.strip() != ""
    )
    df["status_auditoria"] = df.apply(gerar_auditoria, axis=1)

    # Seleciona colunas limpas finais
    colunas_finais = [
        "numero_nf",
        "data_padronizada",
        "fornecedor",
        "cnpj",
        "descricao",
        "categoria",
        "valor_limpo",
        "status_auditoria",
    ]
    df_limpo = df[colunas_finais].rename(
        columns={
            "numero_nf": "Numero_NF",
            "data_padronizada": "Data",
            "fornecedor": "Fornecedor",
            "cnpj": "CNPJ",
            "descricao": "Descricao",
            "categoria": "Categoria",
            "valor_limpo": "Valor_R$",
            "status_auditoria": "Status_Auditoria",
        }
    )

    # 4. Tabela resumo por categoria (removendo duplicatas exatas da soma ou alertando)
    resumo = (
        df_limpo.groupby("Categoria", as_index=False)
        .agg(Qtd_Lancamentos=("Valor_R$", "count"), Total_Reais=("Valor_R$", "sum"))
        .sort_values(by="Total_Reais", ascending=False)
    )
    total_geral = resumo["Total_Reais"].sum()
    resumo["Participacao_%"] = (resumo["Total_Reais"] / total_geral * 100).round(2)

    # 5. Aba exclusiva com o que exige ação humana
    alertas = df_limpo[df_limpo["Status_Auditoria"] != "OK"]

    # 6. Exportação para Excel formatado
    arquivo_saida = "relatorio_fiscal_organizado.xlsx"
    with pd.ExcelWriter(arquivo_saida, engine="openpyxl") as writer:
        df_limpo.to_excel(writer, sheet_name="Lancamentos_Limpos", index=False)
        resumo.to_excel(writer, sheet_name="Resumo_por_Categoria", index=False)
        alertas.to_excel(writer, sheet_name="Alertas_Auditoria", index=False)

        for aba in writer.sheets.values():
            for coluna in aba.columns:
                largura = max(len(str(celula.value or "")) for celula in coluna)
                aba.column_dimensions[coluna[0].column_letter].width = largura + 4

    print(f"Arquivo '{arquivo_saida}' gerado com sucesso!")
    print(f"Total de lançamentos processados: {len(df_limpo)}")
    print(f"Alertas encontrados para revisão: {len(alertas)}")


if __name__ == "__main__":
    main()