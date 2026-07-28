#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
extrair_beneficiarios.py

Automação para extrair a relação de beneficiários titulares de relatórios
SIAPE em PDF ("RELACAO DE RENDIMENTOS POR RUBRICA") e gerar a lista em
Excel (.xlsx), CSV (UTF-8 com BOM) e/ou Markdown (.md).

Funciona com qualquer rubrica que siga esse layout de relatório (Assistência
Pré-Escolar, Auxílio-Alimentação, Auxílio-Transporte, etc.). O script
identifica automaticamente o código da rubrica no cabeçalho do PDF e aplica
a regra de coluna extra correspondente (ver dicionário REGRAS_POR_RUBRICA
abaixo). Se a rubrica não tiver uma regra cadastrada, o script gera apenas
as colunas base, sem inventar uma coluna extra.

Regra comum a todas as rubricas:
  - Somente linhas com SEQ = 0 são consideradas (é a linha vigente do
    titular no mês). Outros códigos de SEQ (6 = retroativo, e eventualmente
    1, 7, 8 etc., cujo significado varia e não é tratado aqui) são
    descartados.

Regras específicas já cadastradas:
  - 00700 (Assistência Pré-Escolar): coluna DEPENDENTES, calculada a partir
    do VALOR pago — cada dependente corresponde a R$ 526,64 (ex.: 526,64 = 1
    dependente; 1.053,28 = 2; 1.579,92 = 3; e assim por diante).
  - 00136 (Auxílio-Alimentação): coluna CARGA_HORARIA, derivada do VALOR
    pago — R$ 1.192,00 = "40h / Dedicação Exclusiva", R$ 596,00 = "20h".
    Valores que não batem com nenhuma dessas duas faixas (geralmente casos
    de admissão/desligamento no meio do mês) recebem o rótulo
    "Pró-rata / valor não padrão".
  - 00951 (Auxílio-Transporte): sem coluna extra. O valor é individualizado
    por servidor (custo real de deslocamento), não segue faixas fixas.

Para tratar uma nova rubrica, basta adicionar uma entrada em
REGRAS_POR_RUBRICA mais abaixo.

Uso:
    python extrair_beneficiarios.py caminho/arquivo.pdf [outro.pdf ...] \
        -f xlsx csv md \
        -o pasta_de_saida

Se a opção -f/--formatos não for informada, o script pergunta
interativamente quais formatos devem ser gerados.

Dependências (instalar uma vez com pip):
    pip install pdfplumber openpyxl --break-system-packages
"""

import argparse
import csv
import re
import sys
from pathlib import Path

try:
    import pdfplumber
except ImportError:
    sys.exit(
        "Dependência ausente: pdfplumber.\n"
        "Instale com: pip install pdfplumber --break-system-packages"
    )

LINE_PATTERN = re.compile(
    r"^(?P<nome>.+?)\s+"
    r"(?P<func>EST\d+)\s+"
    r"(?P<matric>\d+)\s+"
    r"(?P<rd>[RD])\s+"
    r"(?P<seq>\d+)\s+"
    r"(?P<valor>[\d\.]+,\d{2})\s*"
    r"(?P<flag>\w*)$"
)

RUBRICA_PATTERN = re.compile(r"RUBRICA:\s*(?P<codigo>\d+)\s*-\s*(?P<nome_rubrica>.+)")
MESANO_PATTERN = re.compile(r"MES/ANO:\s*(?P<mesano>\S+)")
ORGAO_PATTERN = re.compile(r"ORGAO\s*:\s*(?P<orgao>.+)")


# ---------------------------------------------------------------------------
# Regras de coluna extra por rubrica.
#
# Cada entrada é: "codigo_da_rubrica": {"coluna": "NOME_DA_COLUNA", "funcao": f}
# onde f(valor: float) -> str/int é a função que deriva o valor da coluna
# extra a partir do VALOR pago. Rubricas sem entrada aqui não recebem
# coluna extra.
# ---------------------------------------------------------------------------

def _regra_dependentes_pre_escolar(valor: float) -> int:
    valor_unitario = 526.64  # valor referente a 1 dependente
    return round(valor / valor_unitario)


def _regra_carga_horaria_alimentacao(valor: float) -> str:
    tabela = {
        1192.00: "40h / Dedicação Exclusiva",
        596.00: "20h",
    }
    valor_arredondado = round(valor, 2)
    return tabela.get(valor_arredondado, "Pró-rata / valor não padrão")


REGRAS_POR_RUBRICA = {
    "00700": {"coluna": "DEPENDENTES", "funcao": _regra_dependentes_pre_escolar},
    "00136": {"coluna": "CARGA_HORARIA", "funcao": _regra_carga_horaria_alimentacao},
    # "00951" (Auxílio-Transporte) fica de fora de propósito: sem coluna extra.
}


def valor_para_float(valor_str: str) -> float:
    """Converte '1.053,28' -> 1053.28"""
    return float(valor_str.replace(".", "").replace(",", "."))


def float_para_valor_br(valor: float) -> str:
    """Converte 1053.28 -> '1.053,28'"""
    texto = f"{valor:,.2f}"
    return texto.replace(",", "X").replace(".", ",").replace("X", ".")


def extrair_metadados(texto_paginas: list) -> dict:
    """Extrai código/nome da RUBRICA, MES/ANO e ORGAO do cabeçalho do relatório."""
    metadados = {"rubrica_codigo": None, "rubrica_nome": None, "mesano": None, "orgao": None}
    for texto in texto_paginas:
        if not metadados["rubrica_codigo"]:
            m = RUBRICA_PATTERN.search(texto)
            if m:
                metadados["rubrica_codigo"] = m.group("codigo").strip()
                metadados["rubrica_nome"] = m.group("nome_rubrica").strip()
        if not metadados["mesano"]:
            m = MESANO_PATTERN.search(texto)
            if m:
                metadados["mesano"] = m.group("mesano").strip()
        if not metadados["orgao"]:
            m = ORGAO_PATTERN.search(texto)
            if m:
                metadados["orgao"] = m.group("orgao").strip()
        if metadados["rubrica_codigo"] and metadados["mesano"] and metadados["orgao"]:
            break
    return metadados


def processar_pdf(caminho_pdf: Path) -> tuple:
    """
    Lê o PDF e retorna (linhas, metadados, regra).
    'linhas' é uma lista de dicts apenas com SEQ = 0. Se a rubrica tiver uma
    regra cadastrada em REGRAS_POR_RUBRICA, cada linha também tem a chave
    'extra' com o valor derivado; 'regra' descreve o nome da coluna extra
    (ou é None se a rubrica não tiver regra cadastrada).
    """
    with pdfplumber.open(caminho_pdf) as pdf:
        textos = [pagina.extract_text() or "" for pagina in pdf.pages]

    metadados = extrair_metadados(textos)
    regra = REGRAS_POR_RUBRICA.get(metadados.get("rubrica_codigo"))

    linhas = []
    for texto in textos:
        for linha in texto.split("\n"):
            linha = linha.strip()
            if not linha:
                continue
            m = LINE_PATTERN.match(linha)
            if not m:
                continue
            if m.group("seq") != "0":
                continue  # mantém somente a linha vigente do titular
            valor = valor_para_float(m.group("valor"))
            registro = {
                "nome": m.group("nome").strip(),
                "func": m.group("func"),
                "matricula": m.group("matric"),
                "rd": m.group("rd"),
                "seq": m.group("seq"),
                "valor": valor,
            }
            if regra:
                registro["extra"] = regra["funcao"](valor)
            linhas.append(registro)

    if not linhas:
        print(
            f"[atencao] Nenhuma linha com SEQ=0 foi encontrada em '{caminho_pdf.name}'. "
            "Verifique se o layout do PDF corresponde ao esperado.",
            file=sys.stderr,
        )
    elif not regra:
        codigo = metadados.get("rubrica_codigo") or "desconhecido"
        print(
            f"[info] Rubrica {codigo} não tem regra de coluna extra cadastrada. "
            "Gerando apenas as colunas base.",
        )

    return linhas, metadados, regra


def nome_base_saida(caminho_pdf: Path, metadados: dict) -> str:
    """Gera um nome de arquivo de saída legível a partir dos metadados."""
    if metadados.get("rubrica_codigo") and metadados.get("rubrica_nome"):
        rubrica = f"{metadados['rubrica_codigo']} - {metadados['rubrica_nome']}"
    else:
        rubrica = caminho_pdf.stem
    mesano = metadados.get("mesano") or ""
    base = f"{rubrica} {mesano}".strip()
    base = re.sub(r"[\\/:*?\"<>|]", "-", base)  # remove caracteres inválidos em nomes de arquivo
    base = re.sub(r"\s+", "_", base)
    return base or caminho_pdf.stem


def cabecalho_colunas(regra) -> list:
    base = ["NOME", "FUNC", "MATRICULA", "R/D", "SEQ", "VALOR"]
    if regra:
        base.append(regra["coluna"])
    return base


def valores_linha(linha: dict, regra) -> list:
    base = [
        linha["nome"],
        linha["func"],
        linha["matricula"],
        linha["rd"],
        linha["seq"],
        linha["valor"],
    ]
    if regra:
        base.append(linha["extra"])
    return base


def salvar_xlsx(linhas: list, caminho_saida: Path, titulo: str, regra) -> None:
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Beneficiarios"

    cabecalho = cabecalho_colunas(regra)
    ws.append(cabecalho)

    header_font = Font(name="Arial", bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    for col in range(1, len(cabecalho) + 1):
        cel = ws.cell(row=1, column=col)
        cel.font = header_font
        cel.fill = header_fill
        cel.alignment = Alignment(horizontal="center")

    for linha in linhas:
        valores = valores_linha(linha, regra)
        valores[2] = int(valores[2])  # matricula como número
        valores[4] = int(valores[4])  # seq como número
        ws.append(valores)

    indice_valor = cabecalho.index("VALOR")
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cel in row:
            cel.font = Font(name="Arial")
        row[indice_valor].number_format = "#,##0.00"

    larguras_base = {"A": 42, "B": 8, "C": 12, "D": 6, "E": 6, "F": 12}
    for col, largura in larguras_base.items():
        ws.column_dimensions[col].width = largura
    if regra:
        from openpyxl.utils import get_column_letter

        col_extra = get_column_letter(len(cabecalho))
        ws.column_dimensions[col_extra].width = 22

    ws.freeze_panes = "A2"
    wb.save(caminho_saida)


def salvar_csv_utf8_bom(linhas: list, caminho_saida: Path, regra) -> None:
    with open(caminho_saida, "w", newline="", encoding="utf-8-sig") as f:
        escritor = csv.writer(f)
        escritor.writerow(cabecalho_colunas(regra))
        for linha in linhas:
            valores = valores_linha(linha, regra)
            valores[5] = float_para_valor_br(valores[5])  # VALOR formatado em BR
            escritor.writerow(valores)


def salvar_markdown(linhas: list, caminho_saida: Path, titulo: str, regra) -> None:
    cabecalho = cabecalho_colunas(regra)
    partes = [f"# {titulo}", "", f"Total de beneficiários (SEQ = 0): {len(linhas)}", ""]
    partes.append("| " + " | ".join(cabecalho) + " |")
    partes.append("|" + "---|" * len(cabecalho))
    for linha in linhas:
        valores = valores_linha(linha, regra)
        valores[5] = float_para_valor_br(valores[5])
        partes.append("| " + " | ".join(str(v) for v in valores) + " |")
    caminho_saida.write_text("\n".join(partes), encoding="utf-8")


FORMATOS_DISPONIVEIS = {"xlsx", "csv", "md"}


def perguntar_formatos_interativamente() -> set:
    print("Quais formatos de saída deseja gerar?")
    print("  1) Excel (.xlsx)")
    print("  2) CSV UTF-8 BOM (.csv)")
    print("  3) Markdown (.md)")
    print("  4) Todos")
    resposta = input("Digite os números separados por vírgula (ex.: 1,3) ou 4 para todos: ")
    resposta = resposta.strip()
    mapa = {"1": "xlsx", "2": "csv", "3": "md"}
    if resposta == "4" or resposta.lower() in {"todos", "all"}:
        return set(FORMATOS_DISPONIVEIS)
    escolhidos = set()
    for item in resposta.split(","):
        item = item.strip()
        if item in mapa:
            escolhidos.add(mapa[item])
    if not escolhidos:
        print("Nenhum formato válido selecionado. Gerando todos os formatos por padrão.")
        return set(FORMATOS_DISPONIVEIS)
    return escolhidos


def main():
    parser = argparse.ArgumentParser(
        description="Extrai beneficiários (SEQ=0) de relatórios SIAPE em PDF e exporta "
        "em Excel, CSV (UTF-8 BOM) e/ou Markdown. Detecta a rubrica automaticamente e "
        "aplica a regra de coluna extra correspondente, quando cadastrada."
    )
    parser.add_argument("pdfs", nargs="+", type=Path, help="Caminho(s) do(s) arquivo(s) PDF de entrada")
    parser.add_argument(
        "-f",
        "--formatos",
        nargs="+",
        choices=sorted(FORMATOS_DISPONIVEIS | {"all", "todos"}),
        help="Formatos de saída desejados: xlsx, csv, md (ou 'all'/'todos'). "
        "Se omitido, será perguntado interativamente.",
    )
    parser.add_argument(
        "-o",
        "--saida",
        type=Path,
        default=Path("."),
        help="Pasta onde os arquivos gerados serão salvos (padrão: pasta atual)",
    )
    args = parser.parse_args()

    if args.formatos:
        if "all" in args.formatos or "todos" in args.formatos:
            formatos = set(FORMATOS_DISPONIVEIS)
        else:
            formatos = set(args.formatos)
    else:
        formatos = perguntar_formatos_interativamente()

    args.saida.mkdir(parents=True, exist_ok=True)

    for caminho_pdf in args.pdfs:
        if not caminho_pdf.exists():
            print(f"[erro] Arquivo não encontrado: {caminho_pdf}", file=sys.stderr)
            continue

        print(f"\nProcessando: {caminho_pdf.name}")
        linhas, metadados, regra = processar_pdf(caminho_pdf)
        print(f"  Rubrica detectada: {metadados.get('rubrica_codigo')} - {metadados.get('rubrica_nome')}")
        print(f"  Beneficiários encontrados (SEQ=0): {len(linhas)}")

        if linhas and regra:
            resumo = {}
            for linha in linhas:
                resumo[linha["extra"]] = resumo.get(linha["extra"], 0) + 1
            for chave in sorted(resumo, key=str):
                print(f"    {regra['coluna']} = {chave}: {resumo[chave]} beneficiário(s)")

        rubrica_titulo = (
            f"{metadados['rubrica_codigo']} - {metadados['rubrica_nome']}"
            if metadados.get("rubrica_codigo")
            else caminho_pdf.stem
        )
        titulo = rubrica_titulo
        if metadados.get("mesano"):
            titulo = f"{titulo} — {metadados['mesano']}"
        base = nome_base_saida(caminho_pdf, metadados)

        if "xlsx" in formatos:
            saida = args.saida / f"{base}.xlsx"
            salvar_xlsx(linhas, saida, titulo, regra)
            print(f"  Gerado: {saida}")

        if "csv" in formatos:
            saida = args.saida / f"{base}.csv"
            salvar_csv_utf8_bom(linhas, saida, regra)
            print(f"  Gerado: {saida}")

        if "md" in formatos:
            saida = args.saida / f"{base}.md"
            salvar_markdown(linhas, saida, titulo, regra)
            print(f"  Gerado: {saida}")

    print("\nConcluído.")


if __name__ == "__main__":
    main()
