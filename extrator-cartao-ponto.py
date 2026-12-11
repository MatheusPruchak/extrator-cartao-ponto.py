# ============================================================
# EXTRATOR DE CARTAO PONTO - V5
# PDF -> cruzamento por MATRICULA + validacao por CPF -> Excel
#
# Arquivos na mesma pasta:
#   CARTÃO PONTO_CRT 194.pdf
#   QUADRO DE LOTAÇÃO_CRT 194.xlsx
#
# Saidas:
#   QUADRO DE LOTAÇÃO_CRT 194_PREENCHIDO.xlsx
#   RELATORIO_EXTRACAO_V5.csv
#
# Dependencias:
#   pip install pymupdf openpyxl pytesseract pillow
#   Instalar Tesseract OCR com idioma português (por)
#
# O arquivo Excel original nunca e sobrescrito.
# ============================================================

from pathlib import Path
from collections import defaultdict
import re
import csv
import sys
import fitz
import openpyxl
import pytesseract
from PIL import Image

PASTA = Path(__file__).resolve().parent
ARQUIVO_PDF = PASTA / "CARTÃO PONTO_CRT 194.pdf"
ARQUIVO_EXCEL = PASTA / "QUADRO DE LOTAÇÃO_CRT 194.xlsx"
ARQUIVO_SAIDA = PASTA / "QUADRO DE LOTAÇÃO_CRT 81_PREENCHIDO.xlsx"
ARQUIVO_RELATORIO = PASTA / "RELATORIO_EXTRACAO_V5.csv"

# Se True, não substitui números de página já preenchidos.
PRESERVAR_PAGINAS_EXISTENTES = True
# OCR e usado SOMENTE quando a extração normal não localizar nome ou matrícula.
OCR_DPI = 300
OCR_CLIP_ALTURA = 0.60  # cabeçalho e campos de identificação


def normalizar_numero(valor):
    if valor is None:
        return ""
    return re.sub(r"\D", "", str(valor))


def normalizar_nome(valor):
    if valor is None:
        return ""
    return re.sub(r"\s+", " ", str(valor)).strip().upper()


def normalizar_cpf(valor):
    digitos = normalizar_numero(valor)
    return digitos.zfill(11) if digitos and len(digitos) <= 11 else digitos


def capturar_campo(texto, rotulo, rotulos_seguinte):
    """Captura valor em linha seguinte ou na mesma linha do rótulo."""
    linhas = [re.sub(r"\s+", " ", x).strip() for x in texto.splitlines()]
    rotulo_re = re.compile(rf"^{rotulo}\s*:?\s*(.*)$", re.IGNORECASE)
    outros = re.compile(
        r"^(?:" + "|".join(rotulos_seguinte) + r")\b",
        re.IGNORECASE
    )
    for i, linha in enumerate(linhas):
        m = rotulo_re.match(linha)
        if not m:
            continue
        valor = m.group(1).strip(" :\t")
        if valor:
            return valor
        for prox in linhas[i + 1:i + 4]:
            if not prox:
                continue
            if outros.match(prox):
                break
            return prox
    return ""


def extrair_identificacao(texto):
    rotulos = [
        r"Nome", r"PIS", r"CPF", r"Cargo", r"Matr[ií]cula",
        r"Data de admiss[aã]o", r"Equipe"
    ]
    nome = capturar_campo(texto, r"Nome", rotulos[1:])
    cpf_bruto = capturar_campo(texto, r"CPF", [r"Cargo", r"Matr[ií]cula"])
    matricula_bruta = capturar_campo(
        texto, r"Matr[ií]cula", [r"Data de admiss[aã]o", r"Equipe"]
    )
    matricula_match = re.search(r"(?<!\d)\d{1,10}(?!\d)", matricula_bruta)
    cpf_match = re.search(r"(?<!\d)(?:\d{3}\.?\d{3}\.?\d{3}-?\d{2})(?!\d)", cpf_bruto)
    matricula = normalizar_numero(matricula_match.group(0)) if matricula_match else ""
    cpf = normalizar_numero(cpf_match.group(0)) if cpf_match else ""
    return normalizar_nome(nome), matricula, cpf



def extrair_identificacao_ocr(page):
    """OCR de contingência: lê apenas o cabeçalho quando a extração normal falha."""
    largura = page.rect.width
    altura = page.rect.height * OCR_CLIP_ALTURA
    cabecalho = page.get_pixmap(
        matrix=fitz.Matrix(OCR_DPI / 72, OCR_DPI / 72),
        clip=fitz.Rect(0, 0, largura, altura),
        alpha=False
    )
    imagem = Image.frombytes("RGB", [cabecalho.width, cabecalho.height], cabecalho.samples)
    texto = pytesseract.image_to_string(imagem, lang="por", config="--oem 3 --psm 6")
    texto = texto.replace("\x0c", " ")

    # Procura a linha do campo Empregado para não confundir com Empregador.
    nome = ""
    for linha in texto.splitlines():
        linha_limpa = re.sub(r"\s+", " ", linha).strip()
        m_nome = re.search(
            r"\bEmpregado\s*:?\s*(.+?)(?=\s+Escala\b|\s+N[º°o.]?\s*CTPS\b|\s+Ficha\s+Registro\b|\s+Fun[cç][aã]o\b|\s+CPF\b|$)",
            linha_limpa,
            re.IGNORECASE
        )
        if m_nome:
            nome = normalizar_nome(m_nome.group(1))
            break

    # Matrícula pode aparecer no campo Matrícula ou Ficha Registro.
    matricula = ""
    padroes_matricula = [
        r"Matr[ií]cula\s*:?\s*([0-9]{1,10})",
        r"Ficha\s+Registro\s*:?\s*([0-9]{1,10})"
    ]
    for padrao in padroes_matricula:
        m = re.search(padrao, texto, re.IGNORECASE)
        if m:
            matricula = normalizar_numero(m.group(1))
            break

    # CPF é complementar; não é exigido para aceitar a identificação por OCR.
    cpf = ""
    m_cpf = re.search(r"(?<!\d)(?:\d{3}[. ]?\d{3}[. ]?\d{3}[- ]?\d{2})(?!\d)", texto)
    if m_cpf:
        cpf = normalizar_numero(m_cpf.group(0))

    return nome, matricula, cpf, texto


def carregar_paginas_pdf():
    print("Abrindo PDF...")
    doc = fitz.open(ARQUIVO_PDF)
    total = doc.page_count
    print(f"Total de páginas: {total}")
    encontrados = {}
    sem_matricula = []
    duplicadas = defaultdict(list)
    paginas_ocr = []
    ocr_sem_identificacao = []

    for indice in range(total):
        page = doc.load_page(indice)
        texto = page.get_text("text")
        nome, matricula, cpf = extrair_identificacao(texto)
        pagina = indice + 1
        origem = "EXTRAÇÃO NORMAL"

        # OCR só é acionado se a extração padrão não conseguir nome OU matrícula.
        if not nome or not matricula:
            nome_ocr, matricula_ocr, cpf_ocr, texto_ocr = extrair_identificacao_ocr(page)
            if nome_ocr:
                nome = nome_ocr
            if matricula_ocr:
                matricula = matricula_ocr
            if cpf_ocr:
                cpf = cpf_ocr
            origem = "OCR" if nome and matricula else "OCR SEM IDENTIFICAÇÃO COMPLETA"
            paginas_ocr.append(pagina)

        if not matricula or not nome:
            sem_matricula.append(pagina)
            ocr_sem_identificacao.append(pagina)
            continue

        if matricula in encontrados:
            duplicadas[matricula].append(pagina)
        else:
            encontrados[matricula] = {
                "pagina": pagina, "nome": nome, "cpf": cpf, "origem": origem
            }

        if pagina % 100 == 0 or pagina == total:
            print(f"Leitura PDF: {pagina}/{total} | páginas enviadas ao OCR: {len(paginas_ocr)}")

    doc.close()
    return encontrados, sem_matricula, duplicadas, total, paginas_ocr, ocr_sem_identificacao


def localizar_layout(ws):
    """Identifica layout vertical (LOTE 01) ou horizontal (LOTE 05)."""
    # Layout vertical: cabeçalho na linha 2 e matrícula na coluna C.
    if normalizar_nome(ws.cell(2, 3).value) in {
        "CADASTRO DE FUNCIONÁRIO", "CADASTRO DE FUNCIONARIO"
    }:
        return "vertical"

    # Layout horizontal: rótulos nas colunas A/B, matrícula na linha 3.
    for linha in range(1, min(ws.max_row, 15) + 1):
        for coluna in range(1, min(ws.max_column, 10) + 1):
            valor = normalizar_nome(ws.cell(linha, coluna).value)
            if "CADASTRO DE FUNCION" in valor:
                return "horizontal"
    return None


def processar_excel(paginas_pdf):
    print("Abrindo Quadro de Lotação...")
    wb = openpyxl.load_workbook(ARQUIVO_EXCEL)
    relatorio = []
    totais = {"atualizados": 0, "ja_preenchidos": 0,
              "nao_encontrados": 0, "cpf_divergente": 0,
              "matricula_duplicada_pdf": 0, "somente_pdf": 0}
    matriculas_planilha = set()

    for ws in wb.worksheets:
        layout = localizar_layout(ws)
        if not layout:
            print(f"Aviso: layout não identificado na aba {ws.title}; ignorada.")
            continue

        print(f"Processando aba {ws.title} ({layout})...")

        if layout == "vertical":
            # Cabeçalho na linha 2; funcionários nas linhas seguintes.
            for linha in range(3, ws.max_row + 1):
                matricula = normalizar_numero(ws.cell(linha, 3).value)
                if not matricula or set(matricula) == {"0"}:
                    continue
                matriculas_planilha.add(matricula)
                nome_excel = normalizar_nome(ws.cell(linha, 9).value)
                cpf_excel = normalizar_cpf(ws.cell(linha, 12).value)
                celula_pagina = ws.cell(linha, 8)
                processar_registro(
                    ws, linha, matricula, nome_excel, cpf_excel,
                    celula_pagina, paginas_pdf, relatorio, totais
                )

        elif layout == "horizontal":
            # Matrículas na linha 3; funcionários a partir da coluna C.
            for coluna in range(3, ws.max_column + 1):
                matricula = normalizar_numero(ws.cell(3, coluna).value)
                if not matricula or set(matricula) == {"0"}:
                    continue
                matriculas_planilha.add(matricula)
                nome_excel = normalizar_nome(ws.cell(9, coluna).value)
                cpf_excel = normalizar_cpf(ws.cell(12, coluna).value)
                celula_pagina = ws.cell(8, coluna)
                processar_registro(
                    ws, coluna, matricula, nome_excel, cpf_excel,
                    celula_pagina, paginas_pdf, relatorio, totais,
                    coluna=coluna
                )

    # Cruzamento inverso: matrículas existentes no PDF, mas ausentes no Excel.
    for matricula, dado in paginas_pdf.items():
        if matricula not in matriculas_planilha:
            totais["somente_pdf"] += 1
            relatorio.append([
                "PDF", "", matricula, dado.get("nome", ""),
                "", dado.get("pagina", ""), dado.get("cpf", ""),
                "SOMENTE NO PDF",
                "Matrícula localizada no PDF, mas não encontrada no Quadro de Lotação"
            ])

    wb.save(ARQUIVO_SAIDA)
    return relatorio, totais


def processar_registro(ws, identificador, matricula, nome_excel, cpf_excel,
                       celula_pagina, paginas_pdf, relatorio, totais,
                       coluna=None):
    dado = paginas_pdf.get(matricula)
    nome_ref = nome_excel
    cpf_ref = cpf_excel

    if not dado:
        totais["nao_encontrados"] += 1
        relatorio.append([
            ws.title, identificador, matricula, nome_ref, cpf_ref,
            "", "", "NAO ENCONTRADO", "Matrícula não localizada no PDF"
        ])
        return

    cpf_pdf = dado["cpf"]
    nome_pdf = dado["nome"]
    pagina = dado["pagina"]

    if cpf_ref and cpf_pdf and cpf_ref != cpf_pdf:
        totais["cpf_divergente"] += 1
        status = "CPF DIVERGENTE"
        observacao = f"CPF Excel {cpf_ref} diferente do PDF {cpf_pdf}"
        relatorio.append([
            ws.title, identificador, matricula, nome_ref, cpf_ref,
            pagina, cpf_pdf, status, observacao
        ])
        return

    if celula_pagina.value not in (None, "") and PRESERVAR_PAGINAS_EXISTENTES:
        totais["ja_preenchidos"] += 1
        status = "JA PREENCHIDO"
        observacao = f"Valor existente preservado: {celula_pagina.value}"
    else:
        celula_pagina.value = pagina
        totais["atualizados"] += 1
        status = "OK"
        observacao = ""

    relatorio.append([
        ws.title, identificador, matricula, nome_ref, cpf_ref,
        pagina, cpf_pdf, status,
        observacao or (f"Nome PDF: {nome_pdf}" if nome_ref and nome_pdf and nome_ref != nome_pdf else "")
    ])


def main():
    for arquivo in (ARQUIVO_PDF, ARQUIVO_EXCEL):
        if not arquivo.exists():
            raise FileNotFoundError(f"Arquivo não encontrado: {arquivo.name}")

    paginas_pdf, sem_matricula, duplicadas, total_paginas, paginas_ocr, ocr_sem_identificacao = carregar_paginas_pdf()
    relatorio, totais = processar_excel(paginas_pdf)

    with open(ARQUIVO_RELATORIO, "w", newline="", encoding="utf-8-sig") as f:
        escritor = csv.writer(f, delimiter=";")
        escritor.writerow([
            "Aba", "Linha_ou_Coluna", "Matricula", "Nome_Excel", "CPF_Excel",
            "Pagina_PDF", "CPF_PDF", "Status", "Observacao"
        ])
        escritor.writerows(relatorio)
        for pagina in sem_matricula:
            escritor.writerow(["PDF", "", "", "", "", pagina, "", "SEM MATRICULA",
                               "Página sem matrícula extraível"])
        # Uma linha para CADA página extra: matrícula 3x = 2 páginas duplicadas.
        for matricula, pags in duplicadas.items():
            primeira_pagina = paginas_pdf[matricula]["pagina"]
            total_ocorrencias = 1 + len(pags)
            for numero_ocorrencia, pagina_duplicada in enumerate(pags, start=2):
                escritor.writerow([
                    "PDF", "", matricula, "", "", pagina_duplicada,
                    "", "MATRICULA DUPLICADA",
                    f"Ocorrência {numero_ocorrencia} de {total_ocorrencias}; "
                    f"primeira ocorrência na página {primeira_pagina}"
                ])

    print("\n========== RESUMO V5 ==========")
    print(f"Páginas PDF: {total_paginas}")
    print(f"Matrículas extraídas: {len(paginas_pdf)}")
    print(f"Funcionários atualizados: {totais['atualizados']}")
    print(f"Já preenchidos e preservados: {totais['ja_preenchidos']}")
    print(f"Não encontrados (somente na planilha): {totais['nao_encontrados']}")
    print(f"Somente no PDF (não existem na planilha): {totais['somente_pdf']}")
    print(f"CPF divergente: {totais['cpf_divergente']}")
    print(f"Páginas sem matrícula: {len(sem_matricula)}")
    print(f"Matrículas com repetição no PDF: {len(duplicadas)}")
    print(f"Páginas extras por duplicidade: {sum(len(pags) for pags in duplicadas.values())}")
    print(f"Páginas que precisaram de OCR: {len(paginas_ocr)}")
    print(f"Páginas sem identificação mesmo após OCR: {len(ocr_sem_identificacao)}")
    if paginas_ocr:
        print("Páginas enviadas ao OCR: " + ", ".join(map(str, paginas_ocr)))
    print(f"\nExcel gerado: {ARQUIVO_SAIDA}")
    print(f"Relatório gerado: {ARQUIVO_RELATORIO}")
    input("\nPressione ENTER para fechar...")


if __name__ == "__main__":
    try:
        main()
    except Exception as erro:
        print(f"\nERRO: {erro}")
        input("Pressione ENTER para fechar...")
