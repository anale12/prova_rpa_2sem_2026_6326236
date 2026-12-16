import argparse
import re
import unicodedata
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import pandas as pd
import pdfplumber


DATA = r"(\d{2}/\d{2}/\d{4}|\d{4}-\d{2}-\d{2})\b"
VALOR = r"(?:\d{1,3}(?:[.,]\d{3})+|\d+)[,.]\d{2}"
PADROES = {
    "Fatura": r"^(?:fatura(?: de servicos?)?|invoice|nota de cobranca|recibo)\s+(?:n(?:[oº°.]|umero)?\s*)?:?\s*(\d+(?:[/-]\d+)*)(?![\w/-])",
    "Fornecedor": r"^(?:fornecedor|emitente|razao social)\s*:\s*(.+)$",
    "CNPJ": r"\bcnpj\s*:\s*(\d{2}\.?\d{3}\.?\d{3}/?\d{4}-?\d{2})(?!\d)",
    "NIF": r"\bnif\s*:\s*(\d{9})(?!\d)",
    "Emissão": rf"^(?:emissao|data(?: de emissao)?)\s*:\s*{DATA}",
    "Vencimento": rf"\b(?:data de )?vencimento\s*:\s*{DATA}",
    "Valor total": rf"^(?:valor total|total a pagar|total(?: geral| due)?|amount due)\s*:\s*(?:R\$|BRL|EUR|USD|€|US\$)?\s*({VALOR})\s*(?:BRL|EUR|USD|€)?\s*$",
    "Observação": r"^(?:observacao|observacoes|notas?)\s*:\s*(.+)$",
}


def sem_acentos(texto):
    return "".join(
        letra for letra in unicodedata.normalize("NFD", texto)
        if not unicodedata.combining(letra)
    )


def converter(campo, valor):
    if campo in ("Emissão", "Vencimento"):
        formato = "%d/%m/%Y" if "/" in valor else "%Y-%m-%d"
        return datetime.strptime(valor, formato)
    if campo == "Valor total":
        inteiros = re.sub(r"[.,]", "", valor[:-3])
        return Decimal(f"{inteiros}.{valor[-2:]}")
    return valor


def ler_fatura(arquivo):
    linha = {"Arquivo": arquivo.name, **dict.fromkeys(PADROES), "Moeda": None}
    pendencias = []
    paginas = []

    try:
        with pdfplumber.open(arquivo) as pdf:
            for numero, pagina in enumerate(pdf.pages, start=1):
                texto = pagina.extract_text() or ""
                if texto.strip():
                    paginas.extend(texto.splitlines())
                else:
                    pendencias.append(f"Página {numero} sem texto extraível")
    except Exception as erro:
        pendencias.append(f"Falha ao ler o PDF: {erro}")

    totais = []
    for campo, padrao in PADROES.items():
        encontrados = set()
        for texto in paginas:
            for ocorrencia in re.finditer(padrao, sem_acentos(texto), re.I):
                valor = texto[ocorrencia.start(1):ocorrencia.end(1)].strip()
                try:
                    encontrados.add(converter(campo, valor))
                except ValueError:
                    pendencias.append(f"{campo} inválido")
                if campo == "Valor total":
                    totais.append(texto)

        if len(encontrados) == 1:
            linha[campo] = encontrados.pop()
        elif encontrados:
            pendencias.append(f"{campo} com valores conflitantes")
        elif campo not in ("CNPJ", "NIF", "Observação"):
            pendencias.append(f"{campo} não encontrado")

    if not (linha["CNPJ"] or linha["NIF"]):
        pendencias.append("CNPJ ou NIF não encontrado")

    moedas = {
        moeda for moeda, padrao in (
            ("BRL", r"R\$|\bBRL\b"),
            ("EUR", r"€|\bEUR\b"),
            ("USD", r"US\$|\bUSD\b"),
        ) if any(re.search(padrao, total, re.I) for total in totais)
    }
    if linha["Valor total"] is not None:
        linha["Valor total"] = float(linha["Valor total"])
        if len(moedas) == 1:
            linha["Moeda"] = moedas.pop()
        elif moedas:
            pendencias.append("Moeda com valores conflitantes")
        else:
            pendencias.append("Moeda não informada no total")

    linha["Status"] = "Revisar" if pendencias else "Extraído"
    linha["Pendência"] = " | ".join(dict.fromkeys(pendencias))
    return linha


def main():
    base = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pasta", type=Path, default=base / "pdfs")
    parser.add_argument("--saida", type=Path, default=base / "fatura.xlsx")
    args = parser.parse_args()
    if args.saida.suffix.lower() != ".xlsx":
        parser.error("A saída deve terminar em .xlsx.")

    args.pasta.mkdir(exist_ok=True)
    arquivos = sorted(
        arquivo for arquivo in args.pasta.rglob("*")
        if arquivo.is_file() and arquivo.suffix.lower() == ".pdf"
    )
    if not arquivos:
        print(f"Coloque os PDFs na pasta: {args.pasta}")
        return

    registros = []
    for arquivo in arquivos:
        registro = ler_fatura(arquivo)
        registro["Arquivo"] = str(arquivo.relative_to(args.pasta))
        registros.append(registro)
    dados = pd.DataFrame(registros)
    try:
        with pd.ExcelWriter(
            args.saida, engine="xlsxwriter", datetime_format="dd/mm/yyyy",
            engine_kwargs={"options": {"strings_to_formulas": False, "strings_to_urls": False}},
        ) as excel:
            dados.to_excel(excel, sheet_name="Acompanhamento", index=False)
            aba = excel.sheets["Acompanhamento"]
            aba.freeze_panes(1, 0)
            aba.autofilter(0, 0, len(dados), len(dados.columns) - 1)
            larguras = [24, 16, 38, 23, 14, 14, 14, 16, 45, 10, 14, 78]
            for coluna, largura in enumerate(larguras):
                formato = (
                    excel.book.add_format({"num_format": "#,##0.00"})
                    if dados.columns[coluna] == "Valor total" else None
                )
                aba.set_column(coluna, coluna, largura, formato)
    except PermissionError:
        parser.exit(1, "Feche a planilha no Excel e execute o robô novamente.\n")

    revisar = (dados["Status"] == "Revisar").sum()
    print(f"{len(arquivos)} PDF(s) processado(s), {revisar} para revisar.")
    print(f"Planilha gerada em: {args.saida.resolve()}")


if __name__ == "__main__":
    main()