
# ----------------------------- 1. IMPORTS -----------------------------------

import os
import re
import json
import shutil
import win32com.client

from copy import copy
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


# ----------------------------- 2. CONFIGURAÇÃO -------------------------------

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Pastas de destino de cada fornecedor.
FORNECEDORES = {
    "Fornecedor A": os.path.join(BASE_DIR, "Dados", "Fornecedor_A"),
    "Fornecedor B": os.path.join(BASE_DIR, "Dados", "Fornecedor_B"),
    "Fornecedor C": os.path.join(BASE_DIR, "Dados", "Fornecedor_C"),
    "Fornecedor D": os.path.join(BASE_DIR, "Dados", "Fornecedor_D"),
    "Fornecedor E": os.path.join(BASE_DIR, "Dados", "Fornecedor_E"),
    "Fornecedor F": os.path.join(BASE_DIR, "Dados", "Fornecedor_F"),
    "Fornecedor G": os.path.join(BASE_DIR, "Dados", "Fornecedor_G"),
}

EXTENSOES = (".xlsx", ".xlsm", ".xls", ".xlsb")
EXTENSOES_CONVERTER = (".xls", ".xlsb")

ARQUIVO_LOG = os.path.join(
    BASE_DIR, "Logs", "historico_downloads.json"
)

# Campos de identificação das planilhas.
COLUNAS = {
    "Fornecedor A": {
        "fornecedor": "Campo_Fornecedor_A",
        "cte": "Campo_Documento_A"
    },
    "Fornecedor B": {
        "fornecedor": "Campo_Fornecedor_B",
        "cte": "Campo_Documento_B"
    },
    "Fornecedor C": {
        "fornecedor": "Campo_Fornecedor_C",
        "cte": "Campo_Documento_C"
    }
}

# Diretório dos arquivos TXT exportados do sistema financeiro.
PASTA_RELATORIOS_SAP = os.path.join(
    BASE_DIR, "Dados", "Relatorios_SAP"
)

TAMANHO_FONTE = {
    "Fornecedor B": 10,
}

# Regras de classificação do documento.
STATUS_CLEARING = [
    ("1000", "ESTORNO"),
    ("200", "QUITADO"),
    ("202", "QUITADO"),
    ("120", "QUITADO"),
]

STATUS_SEM_CLEARING = "POSTADO"
PREFIXO_STATUS_SAP = "(!)"

# Histórico dos relatórios utilizados.
PASTA_HISTORICO_RELATORIOS = os.path.join(
    BASE_DIR, "Dados", "Historico_Relatorios"
)

COLUNA_FORNECEDOR_RELATORIO = "Q"

NOMES_RELATORIO = {
    "Fornecedor A": "FORNECEDOR A",
    "Fornecedor B": "FORNECEDOR B",
    "Fornecedor C": "FORNECEDOR C",
    "Fornecedor D": "FORNECEDOR D",
    "Fornecedor E": "FORNECEDOR E",
    "Fornecedor F": "FORNECEDOR F",
    "Fornecedor G": "FORNECEDOR G",
}

# Abas e respectivas colunas do relatório consolidado.
ABAS_RELATORIO = [
    {"aba": "Aba 1", "cte": "C", "fornecedor": "Q", "status": "P", "linha": 2},
    {"aba": "Aba 2", "cte": "C", "fornecedor": "L", "status": "Q", "linha": 2},
    {"aba": "Aba 3", "cte": "C", "fornecedor": "O", "status": "AW", "linha": 2},
]

COLUNA_CTE_RELATORIO = "C"
COLUNA_STATUS_RELATORIO = "P"
LINHA_INICIAL_RELATORIO = 2

# Configuração dos controles de cada fornecedor.
CONTROLE = {
    "Fornecedor A": [
        {"aba": "Aba A1", "cte": "M", "status": "P", "linha": 3},
        {"aba": "Aba A2", "cte": "K", "status": "N", "linha": 3},
        {"aba": "Aba A3", "cte": "C", "status": "O", "linha": 3},
        {"aba": "Aba A4", "cte": "C", "status": "O", "linha": 3},
        {"aba": "Aba A5", "cte": "J", "status": "L", "linha": 3}
    ],

    "Fornecedor B": [
        {"aba": None, "cte": "B", "status": "H", "linha": 3},
    ],

    "Fornecedor C": [
        {"aba": None, "cte": ["C", "D"], "status": "G", "linha": 3}
    ],

    "Fornecedor D": [
        {"aba": None, "cte": "A", "status": "G", "linha": 2}
    ],

    "Fornecedor E": [
        {"aba": None, "cte": "E", "status": "O", "linha": 3}
    ],

    "Fornecedor F": [
        {"aba": None, "cte": "E", "status": "L", "linha": 2,
         "ate_ultima_com_conteudo": True}
    ],

    "Fornecedor G": [
        {"aba": None, "cte": ["J", "C"], "status": "M", "linha": 2}
    ]
}


# ----------------------------- 3. LOG ----------------------------------------

def carregar_log():

    if os.path.exists(ARQUIVO_LOG):
        with open(ARQUIVO_LOG, "r", encoding="utf-8") as arquivo:
            log = json.load(arquivo)
    else:
        log = {}

    log.setdefault("_controles", {})
    log.setdefault("_arquivos", {})
    log.setdefault("_caminhos_controles", {})
    log.setdefault("_alteracoes", [])

    return log


def salvar_log(log):

    pasta_log = os.path.dirname(ARQUIVO_LOG)

    if pasta_log:
        os.makedirs(pasta_log, exist_ok=True)

    with open(ARQUIVO_LOG, "w", encoding="utf-8") as arquivo:
        json.dump(log, arquivo, ensure_ascii=False, indent=2)


# ----------------------------- 4. OUTLOOK ------------------------------------

def indexar_pastas(pasta, indice):

    indice.setdefault(pasta.Name.strip().lower(), pasta)

    for subpasta in pasta.Folders:
        indexar_pastas(subpasta, indice)


def montar_indice(outlook):

    ns = outlook.GetNamespace("MAPI")
    indice = {}

    for raiz in ns.Folders:
        indexar_pastas(raiz, indice)

    return indice


# ----------------------------- 5. ARQUIVOS -----------------------------------

def caminho_livre(caminho):

    base, extensao = os.path.splitext(caminho)
    numero = 1

    while os.path.exists(caminho):
        caminho = f"{base} ({numero}){extensao}"
        numero += 1

    return caminho


def converter_xls_para_xlsx(caminho):

    if not caminho.lower().endswith(EXTENSOES_CONVERTER):
        return caminho

    novo = caminho_livre(os.path.splitext(caminho)[0] + ".xlsx")

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    try:
        wb = excel.Workbooks.Open(os.path.abspath(caminho))
        wb.SaveAs(os.path.abspath(novo), FileFormat=51)
        wb.Close(False)
    finally:
        excel.Quit()

    os.remove(caminho)

    print(f"[CONVERTIDO] {caminho} -> {novo}")

    return novo


def normalizar_nome(valor):

    if valor is None:
        return ""

    texto = str(valor).replace("_", " ").casefold()

    return re.sub(r"\s+", " ", texto).strip()


def normalizar_cte(valor):

    if valor is None:
        return ""

    texto = str(valor).strip()

    if texto.lower() in ("none", "nan", ""):
        return ""

    if re.fullmatch(r"\d+\.0+", texto):
        texto = texto.split(".")[0]

    texto = re.sub(r"\s+", "", texto)

    match = re.fullmatch(r"[A-Za-z]+\d*-(\d+)-\d+", texto)

    if match:
        texto = match.group(1).lstrip("0")

    return texto


def juntar_planilhas(caminhos, destino, linha_dados):

    wb_base = load_workbook(caminhos[0])
    ws_base = wb_base.worksheets[0]

    for caminho in caminhos[1:]:
        wb = load_workbook(caminho, data_only=True)
        ws = wb.worksheets[0]

        for linha in ws.iter_rows(min_row=linha_dados, values_only=True):
            if any(valor is not None for valor in linha):
                ws_base.append(linha)

        wb.close()

    wb_base.save(destino)
    wb_base.close()


# ----------------------------- 6. DOWNLOAD -----------------------------------

def baixar_de_pasta(pasta, destino_dir, fornecedor, log):

    os.makedirs(destino_dir, exist_ok=True)

    itens = pasta.Items
    itens.Sort("[ReceivedTime]", True)

    ja_baixados = log.get(fornecedor, [])
    caminhos_baixados = log["_arquivos"]

    for email in itens:

        if getattr(email, "Class", None) != 43:
            continue

        for anexo in email.Attachments:

            nome = anexo.FileName

            if not nome.lower().endswith(EXTENSOES):
                continue

            chave = f"{email.ReceivedTime:%Y-%m-%d %H:%M:%S}|{nome}"

            if chave in ja_baixados:

                caminho_existente = caminhos_baixados.get(chave)

                if caminho_existente and os.path.isfile(caminho_existente):
                    return "ja_baixado", caminho_existente, chave

                if not caminho_existente:

                    prefixo = f"faturamento_{fornecedor}_"

                    candidatos = [
                        os.path.join(destino_dir, arquivo)
                        for arquivo in os.listdir(destino_dir)
                        if arquivo.startswith(prefixo)
                        and arquivo.lower().endswith(EXTENSOES)
                    ]

                    if candidatos:

                        caminho_existente = max(
                            candidatos,
                            key=os.path.getmtime
                        )

                        caminhos_baixados[chave] = caminho_existente
                        salvar_log(log)

                        return "ja_baixado", caminho_existente, chave

                return "arquivo_ausente", None, chave

            anexos_xls = [
                a for a in email.Attachments
                if a.FileName.lower().endswith(EXTENSOES)
            ]

            data_hoje = datetime.now().strftime("%Y-%m-%d")
            extensao = os.path.splitext(nome)[1]
            partes = []

            for i, a in enumerate(anexos_xls, start=1):

                if len(anexos_xls) == 1:
                    nome_parte = f"faturamento_{fornecedor}_{data_hoje}{extensao}"
                else:
                    nome_parte = f"parte{i}_{fornecedor}_{data_hoje}{extensao}"

                caminho_parte = caminho_livre(
                    os.path.join(destino_dir, nome_parte)
                )

                a.SaveAsFile(caminho_parte)
                partes.append(caminho_parte)

            if len(partes) == 1:
                destino = partes[0]

            else:

                partes = [
                    converter_xls_para_xlsx(p)
                    for p in partes
                ]

                destino = caminho_livre(
                    os.path.join(
                        destino_dir,
                        f"faturamento_{fornecedor}_{data_hoje}.xlsx"
                    )
                )

                linha_dados = CONTROLE[fornecedor][0]["linha"]

                juntar_planilhas(partes, destino, linha_dados)

            log.setdefault(fornecedor, []).append(chave)
            log["_arquivos"][chave] = destino

            salvar_log(log)

            return "novo", destino, chave

    return "sem_planilha", None, None


# ----------------------------- 7. CONTROLE -----------------------------------

def copiar_planilha(caminho_origem, destino_dir, fornecedor):

    if not os.path.isfile(caminho_origem):
        raise FileNotFoundError(
            f"Planilha original nao encontrada: {caminho_origem}"
        )

    os.makedirs(destino_dir, exist_ok=True)

    data_hoje = datetime.now().strftime("%Y-%m-%d")
    extensao = os.path.splitext(caminho_origem)[1]

    nome_controle = f"Controle_{fornecedor}_{data_hoje}{extensao}"

    caminho_controle = caminho_livre(
        os.path.join(destino_dir, nome_controle)
    )

    shutil.copy2(caminho_origem, caminho_controle)

    print(f"[CONTROLE CRIADO] {caminho_controle}")

    return caminho_controle


# ----------------------------- 8. RELATÓRIO ----------------------------------

def localizar_relatorio():

    if not os.path.isdir(PASTA_HISTORICO_RELATORIOS):
        raise FileNotFoundError(
            f"Pasta de histórico não encontrada: {PASTA_HISTORICO_RELATORIOS}"
        )

    candidatos = []
    padrao_data = re.compile(r"(\d{4})\.(\d{2})\.(\d{2})")

    for raiz, pastas, arquivos in os.walk(PASTA_HISTORICO_RELATORIOS):

        pastas[:] = [
            pasta for pasta in pastas
            if not pasta.startswith("~$")
        ]

        for arquivo in arquivos:

            if arquivo.startswith("~$"):
                continue

            if not arquivo.lower().endswith((".xlsx", ".xlsm")):
                continue

            if "Relatorio Consolidado".casefold() not in arquivo.casefold():
                continue

            caminho = os.path.join(raiz, arquivo)
            datas = padrao_data.findall(caminho)

            if datas:
                ano, mes, dia = datas[-1]

                try:
                    data_relatorio = datetime(
                        int(ano), int(mes), int(dia)
                    )
                except ValueError:
                    data_relatorio = datetime.min
            else:
                data_relatorio = datetime.min

            candidatos.append(
                (
                    data_relatorio,
                    os.path.getmtime(caminho),
                    caminho
                )
            )

    if not candidatos:
        raise FileNotFoundError(
            "Nenhum relatório compatível foi encontrado."
        )

    candidatos.sort(reverse=True)

    caminho = candidatos[0][2]

    print(f"[RELATÓRIO] Arquivo selecionado: {caminho}")

    return caminho


# ----------------------------- 9. LEITURA DO RELATÓRIO ------------------------

def ler_aba_relatorio(ws, cfg):

    resultado = {f: {} for f in NOMES_RELATORIO}

    for linha in range(cfg["linha"], ws.max_row + 1):

        cte = normalizar_cte(ws[f"{cfg['cte']}{linha}"].value)
        cte = re.sub(r"^(\d+)-\d+$", r"\1", cte)

        if not cte:
            continue

        nome_linha = normalizar_nome(
            ws[f"{cfg['fornecedor']}{linha}"].value
        )

        fornecedor_da_linha = None

        for fornecedor, termo in NOMES_RELATORIO.items():

            if normalizar_nome(termo) in nome_linha:
                fornecedor_da_linha = fornecedor
                break

        if fornecedor_da_linha is None:
            continue

        status = ws[f"{cfg['status']}{linha}"].value
        destino = resultado[fornecedor_da_linha]

        if cte not in destino:
            destino[cte] = status
        elif destino[cte] != status:
            destino[cte] = "Duplicado no relatório"

    return resultado


def carregar_status_relatorio(caminho_relatorio):

    if not os.path.isfile(caminho_relatorio):
        raise FileNotFoundError(
            f"Relatório não encontrado: {caminho_relatorio}"
        )

    print(f"[RELATÓRIO] Lendo arquivo: {caminho_relatorio}")

    wb = load_workbook(
        caminho_relatorio,
        read_only=False,
        data_only=True
    )

    try:

        status_por_fornecedor = {f: {} for f in NOMES_RELATORIO}

        for cfg in ABAS_RELATORIO:

            if cfg["aba"] not in wb.sheetnames:
                print(
                    f"  [ABA NÃO ENCONTRADA] {cfg['aba']}. "
                    f"Disponíveis: {wb.sheetnames}"
                )
                continue

            lido = ler_aba_relatorio(wb[cfg["aba"]], cfg)
            novos = 0

            for fornecedor, ctes in lido.items():

                destino = status_por_fornecedor[fornecedor]

                for cte, status in ctes.items():

                    if cte not in destino or destino[cte] in (None, ""):
                        destino[cte] = status
                        novos += 1

            print(
                f"  [ABA: {cfg['aba']}] "
                f"Documentos novos aproveitados: {novos}"
            )

        if not any(status_por_fornecedor.values()):
            raise ValueError(
                "Nenhum documento foi encontrado nas abas configuradas."
            )

        for fornecedor, ctes in status_por_fornecedor.items():
            print(f"  {fornecedor}: {len(ctes)} documentos únicos")

        return status_por_fornecedor

    finally:
        wb.close()


# ----------------------------- 10. LEITURA DOS TXT ----------------------------

def chave_relatorio_sap(valor):

    texto = normalizar_cte(valor).upper()

    texto = re.sub(r"^(\d+)-\d+$", r"\1", texto)

    return texto.lstrip("0")


def listar_arquivos_sap():

    if not os.path.isdir(PASTA_RELATORIOS_SAP):
        raise FileNotFoundError(
            f"Pasta de arquivos não encontrada: {PASTA_RELATORIOS_SAP}"
        )

    arquivos = []

    for nome in os.listdir(PASTA_RELATORIOS_SAP):

        base, extensao = os.path.splitext(nome)

        if nome.startswith("~$") or extensao.lower() != ".txt":
            continue

        if "-" in base:
            continue

        arquivos.append(os.path.join(PASTA_RELATORIOS_SAP, nome))

    return sorted(arquivos)


def classificar_clearing(clearing):

    numero = "" if clearing is None else str(clearing).strip()

    if not numero:
        return STATUS_SEM_CLEARING

    for prefixo, nome in STATUS_CLEARING:

        if numero.startswith(prefixo):
            return nome

    return f"CLEARING NÃO MAPEADO ({numero})"


def resumir_status_sap(statuses):

    if len(statuses) == 1:
        return PREFIXO_STATUS_SAP + next(iter(statuses))

    return (
        PREFIXO_STATUS_SAP
        + "DUPLICADO: "
        + " / ".join(sorted(statuses))
    )


def dividir_linha_sap(linha):

    return [parte.strip() for parte in linha.strip().strip("|").split("|")]


def carregar_relatorios_sap():

    arquivos = listar_arquivos_sap()

    if not arquivos:
        raise FileNotFoundError(
            f"Nenhum arquivo TXT compatível encontrado em {PASTA_RELATORIOS_SAP}"
        )

    notas = {}
    linhas_lidas = 0

    for caminho in arquivos:

        print(f"[ARQUIVO] Lendo: {os.path.basename(caminho)}")

        col_ref = None
        col_clr = None

        with open(caminho, "r", encoding="latin-1") as arquivo:

            for linha in arquivo:

                if "|" not in linha:
                    continue

                partes = dividir_linha_sap(linha)
                nomes = [p.casefold() for p in partes]

                if (
                    "reference" in nomes
                    and any(n.startswith("clrng") for n in nomes)
                ):

                    col_ref = nomes.index("reference")

                    col_clr = next(
                        i for i, n in enumerate(nomes)
                        if n.startswith("clrng")
                    )

                    continue

                if col_ref is None or col_ref >= len(partes):
                    continue

                referencia = partes[col_ref]

                if not referencia or set(referencia) <= set("-+="):
                    continue

                clearing = partes[col_clr] if col_clr < len(partes) else ""

                chave = chave_relatorio_sap(referencia)

                if not chave:
                    continue

                notas.setdefault(chave, set()).add(
                    classificar_clearing(clearing)
                )

                linhas_lidas += 1

    if not notas:
        raise ValueError(
            "Nenhuma linha com os campos Reference e Clrng doc. foi encontrada."
        )

    print(
        f"[ARQUIVOS] {len(arquivos)} arquivo(s), "
        f"{linhas_lidas} linha(s), {len(notas)} documento(s) únicos."
    )

    return notas


# ----------------------------- 11. ATUALIZAÇÃO DOS CONTROLES ------------------

def formatar_como_tabela(ws, linha_cabecalho, coluna_status):

    primeira_col = ws.min_column
    ultima_col = max(ws.max_column, coluna_status)
    ultima_linha = ws.max_row

    vistos = set()

    for col in range(primeira_col, ultima_col + 1):

        celula = ws.cell(row=linha_cabecalho, column=col)

        nome = (
            str(celula.value).strip()
            if celula.value is not None
            else ""
        )

        if not nome:
            nome = f"Coluna{col}"

        base = nome
        n = 2

        while nome.lower() in vistos:
            nome = f"{base}_{n}"
            n += 1

        vistos.add(nome.lower())
        celula.value = nome

    ref = (
        f"{get_column_letter(primeira_col)}{linha_cabecalho}:"
        f"{get_column_letter(ultima_col)}{ultima_linha}"
    )

    if ws.tables:

        tabela = next(iter(ws.tables.values()))
        tabela.ref = ref
        tabela.tableColumns = []

        if tabela.autoFilter is not None:
            tabela.autoFilter.ref = ref

    else:

        nome_tabela = re.sub(r"\W", "_", f"Controle_{ws.title}")

        tabela = Table(displayName=nome_tabela, ref=ref)

        tabela.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showRowStripes=True
        )

        ws.add_table(tabela)


def aplicar_tamanho_fonte(ws, tamanho):

    for linha in ws.iter_rows():

        for celula in linha:

            fonte = copy(celula.font)
            fonte.sz = tamanho
            celula.font = fonte


def achar_coluna_status(ws, config, linha_inicial):

    coluna_config = ws[f"{config['status']}1"].column

    for linha in range(1, linha_inicial + 1):

        achadas = [
            coluna
            for coluna in range(1, ws.max_column + 1)
            if normalizar_nome(
                ws.cell(row=linha, column=coluna).value
            ) == "status"
        ]

        if achadas:

            coluna = (
                coluna_config
                if coluna_config in achadas
                else achadas[0]
            )

            return coluna, linha

    return None, None


def achar_coluna_observacao(ws, linha_cabecalho, coluna_status):

    ultima = coluna_status

    for coluna in range(1, ws.max_column + 1):

        valor = ws.cell(row=linha_cabecalho, column=coluna).value

        if valor is None or str(valor).strip() == "":
            continue

        if normalizar_nome(valor).startswith("observa"):
            return coluna, True

        ultima = max(ultima, coluna)

    return ultima + 1, False


def estender_filtro(ws, linha_cabecalho, coluna_nova):

    if ws.tables:
        formatar_como_tabela(ws, linha_cabecalho, coluna_nova)

    elif ws.auto_filter.ref:

        inicio = ws.auto_filter.ref.split(":")[0]

        ws.auto_filter.ref = (
            f"{inicio}:{get_column_letter(coluna_nova)}{ws.max_row}"
        )


def preparar_coluna_observacao(
    ws,
    linha_cabecalho,
    coluna_status,
    linha_inicial,
    ultima_linha=None
):

    if ultima_linha is None:
        ultima_linha = ws.max_row

    coluna_obs, existia = achar_coluna_observacao(
        ws, linha_cabecalho, coluna_status
    )

    if not existia:

        cab_status = ws.cell(
            row=linha_cabecalho,
            column=coluna_status
        )

        cab_obs = ws.cell(
            row=linha_cabecalho,
            column=coluna_obs
        )

        cab_obs.value = "Observação"
        cab_obs._style = copy(cab_status._style)

        ws.column_dimensions[
            get_column_letter(coluna_obs)
        ].width = 45

        for linha in range(linha_inicial, ultima_linha + 1):

            ws.cell(
                row=linha,
                column=coluna_obs
            )._style = copy(
                ws.cell(
                    row=linha,
                    column=coluna_status
                )._style
            )

        estender_filtro(ws, linha_cabecalho, coluna_obs)

    return coluna_obs, existia


def ultima_linha_com_conteudo(ws, minimo=1):

    ultima = minimo

    for (linha, _coluna), celula in ws._cells.items():

        if celula.value is None or str(celula.value).strip() == "":
            continue

        if linha > ultima:
            ultima = linha

    return ultima


def atualizar_aba(
    ws,
    config,
    status_por_cte,
    ctes_sap,
    ws_origem=None,
    alteracoes=None
):

    linha_inicial = config["linha"]

    colunas_cte_cfg = config["cte"]

    if isinstance(colunas_cte_cfg, str):
        colunas_cte_cfg = [colunas_cte_cfg]

    colunas_cte = [
        ws[f"{letra}1"].column
        for letra in colunas_cte_cfg
    ]

    coluna_status, linha_cabecalho = achar_coluna_status(
        ws, config, linha_inicial
    )

    criou_coluna = coluna_status is None

    if criou_coluna:

        coluna_status = ws[f"{config['status']}1"].column
        linha_cabecalho = linha_inicial - 1

        celula_cabecalho = ws.cell(
            row=linha_cabecalho,
            column=coluna_status
        )

        if (
            celula_cabecalho.value is None
            or str(celula_cabecalho.value).strip() == ""
        ):
            celula_cabecalho.value = "Status"

    else:
        linha_inicial = linha_cabecalho + 1

    ultima_linha = ws.max_row

    if config.get("ate_ultima_com_conteudo"):

        ultima_linha = ultima_linha_com_conteudo(
            ws, linha_inicial
        )

        print(
            f"    Última linha com conteúdo: {ultima_linha} "
            f"(o Excel reporta {ws.max_row})"
        )

    coluna_obs = None
    obs_existia = False

    encontrados = 0
    no_sap = 0
    nao_encontrados = 0
    sem_cte = 0
    duplicados = 0
    status_vazios = 0
    notas_movidas = 0

    for linha in range(linha_inicial, ultima_linha + 1):

        candidatos = []

        for coluna in colunas_cte:

            valor = normalizar_cte(
                ws.cell(row=linha, column=coluna).value
            )

            if valor:
                candidatos.append(valor)

        if not candidatos:
            sem_cte += 1
            continue

        nota_origem = ""

        if ws_origem is not None and not criou_coluna:

            valor_origem = ws_origem.cell(
                row=linha,
                column=coluna_status
            ).value

            if (
                valor_origem is not None
                and normalizar_nome(valor_origem) not in ("", "status")
            ):
                nota_origem = str(valor_origem).strip()

        if nota_origem:

            if coluna_obs is None:

                coluna_obs, obs_existia = preparar_coluna_observacao(
                    ws,
                    linha_cabecalho,
                    coluna_status,
                    linha_inicial,
                    ultima_linha
                )

            texto = f"Status de origem: {nota_origem}"

            obs_antiga = (
                ws_origem.cell(
                    row=linha,
                    column=coluna_obs
                ).value
                if obs_existia
                else None
            )

            if obs_antiga is not None and str(obs_antiga).strip():
                texto = f"{str(obs_antiga).strip()} | {texto}"

            ws.cell(
                row=linha,
                column=coluna_obs
            ).value = texto

            notas_movidas += 1

        cte_achado = next(
            (c for c in candidatos if c in status_por_cte),
            None
        )

        if cte_achado is None:

            status_sap = None

            for c in candidatos:

                chave = chave_relatorio_sap(c)

                if chave and chave in ctes_sap:

                    status_sap = resumir_status_sap(
                        ctes_sap[chave]
                    )

                    break

            if status_sap is not None:

                status = status_sap
                no_sap += 1

            else:

                status = "Não encontrado"
                nao_encontrados += 1

        else:

            status = status_por_cte[cte_achado]

            if status == "Duplicado no relatório":
                duplicados += 1

            elif status is None or str(status).strip() == "":

                status = "Status vazio no relatório"
                status_vazios += 1

            else:
                encontrados += 1

        if alteracoes is not None:

            antigo = ws.cell(
                row=linha,
                column=coluna_status
            ).value

            antigo_txt = (
                ""
                if antigo is None
                else str(antigo).strip()
            )

            novo_txt = (
                ""
                if status is None
                else str(status).strip()
            )

            if antigo_txt != novo_txt:

                alteracoes.append({
                    "aba": ws.title,
                    "linha": linha,
                    "cte": candidatos[0],
                    "de": antigo_txt or "(vazio)",
                    "para": novo_txt or "(vazio)",
                })

        ws.cell(
            row=linha,
            column=coluna_status
        ).value = status

    if criou_coluna and not ws.auto_filter.ref:
        formatar_como_tabela(
            ws,
            linha_cabecalho,
            coluna_status
        )

    print(
        f"  [ABA: {ws.title}]\n"
        f"    Coluna Status: {'criada' if criou_coluna else 'já existia'}\n"
        f"    Documentos encontrados: {encontrados}\n"
        f"    Encontrados no sistema: {no_sap}\n"
        f"    Não encontrados: {nao_encontrados}\n"
        f"    Duplicados no relatório: {duplicados}\n"
        f"    Com status vazio: {status_vazios}\n"
        f"    Anotações movidas para Observação: {notas_movidas}\n"
        f"    Linhas sem documento: {sem_cte}"
    )

    for l in range(linha_inicial, linha_inicial + 3):

        for coluna in colunas_cte:

            bruto = ws.cell(row=l, column=coluna).value

            print(
                "    Controle:",
                repr(bruto),
                "->",
                repr(normalizar_cte(bruto))
            )


def atualizar_status_controle(
    caminho_controle,
    status_por_cte,
    fornecedor,
    ctes_sap,
    caminho_original=None,
    alteracoes=None
):

    if not os.path.isfile(caminho_controle):
        raise FileNotFoundError(
            f"Controle não encontrado: {caminho_controle}"
        )

    if fornecedor not in CONTROLE:
        raise KeyError(
            f"Fornecedor '{fornecedor}' não cadastrado."
        )

    extensao = os.path.splitext(caminho_controle)[1].lower()

    wb = load_workbook(
        caminho_controle,
        keep_vba=(extensao == ".xlsm")
    )

    wb_origem = None

    if caminho_original and os.path.isfile(caminho_original):
        wb_origem = load_workbook(
            caminho_original,
            data_only=True
        )

    try:

        print(f"[CONTROLE] Fornecedor: {fornecedor}")

        abas_ausentes = []

        for config in CONTROLE[fornecedor]:

            nome_aba = config.get("aba")

            if nome_aba is None:
                ws = wb.worksheets[0]

            elif nome_aba in wb.sheetnames:
                ws = wb[nome_aba]

            else:

                print(f"  [ABA NÃO ENCONTRADA] {nome_aba}")
                abas_ausentes.append(nome_aba)
                continue

            ws_origem = (
                wb_origem[ws.title]
                if wb_origem is not None
                and ws.title in wb_origem.sheetnames
                else None
            )

            atualizar_aba(
                ws,
                config,
                status_por_cte,
                ctes_sap,
                ws_origem,
                alteracoes
            )

            if fornecedor in TAMANHO_FONTE:
                aplicar_tamanho_fonte(
                    ws,
                    TAMANHO_FONTE[fornecedor]
                )

        wb.save(caminho_controle)

        print(
            f"[CRUZAMENTO CONCLUÍDO] {fornecedor} | "
            f"Salvo: {caminho_controle}"
        )

        if abas_ausentes:

            raise ValueError(
                f"Abas não encontradas: {', '.join(abas_ausentes)}. "
                f"Abas disponíveis: {wb.sheetnames}"
            )

    finally:

        wb.close()

        if wb_origem is not None:
            wb_origem.close()


# ----------------------------- 12. PROGRAMA PRINCIPAL -------------------------

def main():

    outlook = win32com.client.Dispatch("Outlook.Application")
    indice = montar_indice(outlook)

    log = carregar_log()

    log.setdefault("_controles", {})
    log.setdefault("_arquivos", {})
    log.setdefault("_caminhos_controles", {})

    # Carrega os dados do relatório antes de iniciar os controles.

    try:

        caminho_relatorio = localizar_relatorio()

        status_por_cte = carregar_status_relatorio(
            caminho_relatorio
        )

        if not any(status_por_cte.values()):

            raise ValueError(
                "O relatório foi localizado, mas nenhum documento foi carregado."
            )

        total_ctes = sum(
            len(v)
            for v in status_por_cte.values()
        )

        print(
            f"[RELATÓRIO OK] {total_ctes} documentos carregados."
        )

    except Exception as erro:

        print(
            f"[ERRO RELATÓRIO] {type(erro).__name__}: {erro}"
        )

        print(
            "[CANCELADO] A execução foi interrompida."
        )

        return []

    # Carrega os arquivos de referência do sistema.

    try:

        ctes_sap = carregar_relatorios_sap()

    except Exception as erro:

        print(
            f"[ERRO ARQUIVOS] {type(erro).__name__}: {erro}"
        )

        print(
            "[CANCELADO] A execução foi interrompida."
        )

        return []

    # Contadores da execução.

    novos_downloads = []
    ja_baixados = []
    controles_criados = []
    controles_atualizados = []
    sem_planilha = []
    sem_pasta = []
    sem_destino = []
    erros = []

    # Processamento individual dos fornecedores.

    for fornecedor, destino_dir in FORNECEDORES.items():

        print(f"\n{'=' * 55}")
        print(f"FORNECEDOR: {fornecedor}")
        print(f"{'=' * 55}")

        alteracoes = []

        if not destino_dir:

            print(f"[SEM DESTINO] {fornecedor}")
            sem_destino.append(fornecedor)
            continue

        pasta = indice.get(
            fornecedor.strip().lower()
        )

        if pasta is None:

            print(
                f"[SEM PASTA] Não encontrei a pasta "
                f"'{fornecedor}' no Outlook."
            )

            sem_pasta.append(fornecedor)
            continue

        try:

            # Localiza o último arquivo recebido ou reutiliza o download.

            status_download, caminho_original, chave = baixar_de_pasta(
                pasta,
                destino_dir,
                fornecedor,
                log
            )

            if status_download == "sem_planilha":

                print(
                    f"[SEM PLANILHA] Nenhum anexo compatível "
                    f"encontrado para {fornecedor}."
                )

                sem_planilha.append(fornecedor)
                continue

            if status_download == "arquivo_ausente":

                print(
                    f"[ERRO DOWNLOAD] Arquivo registrado no histórico "
                    f"não encontrado para {fornecedor}."
                )

                erros.append(fornecedor)
                continue

            if not caminho_original or not os.path.isfile(caminho_original):

                raise FileNotFoundError(
                    f"A planilha original não existe: {caminho_original}"
                )

            # Converte os formatos que não podem ser lidos pelo openpyxl.

            if caminho_original.lower().endswith(EXTENSOES_CONVERTER):

                caminho_original = converter_xls_para_xlsx(
                    caminho_original
                )

                log["_arquivos"][chave] = caminho_original
                salvar_log(log)

            if status_download == "novo":

                print(f"[NOVO DOWNLOAD] {caminho_original}")
                novos_downloads.append(fornecedor)

            else:

                print(f"[DOWNLOAD REUTILIZADO] {caminho_original}")
                ja_baixados.append(fornecedor)

            # Verifica se já existe um controle para o mesmo arquivo.

            registro_controle = log["_caminhos_controles"].get(
                fornecedor, {}
            )

            if isinstance(registro_controle, str):

                registro_controle = {
                    "chave": log["_controles"].get(fornecedor),
                    "caminho": registro_controle
                }

            mesmo_email = (
                registro_controle.get("chave") == chave
            )

            caminho_controle = registro_controle.get("caminho")

            controle_existe = (
                mesmo_email
                and caminho_controle
                and os.path.isfile(caminho_controle)
                and not caminho_controle.lower().endswith(
                    EXTENSOES_CONVERTER
                )
            )

            if not controle_existe:

                caminho_controle = copiar_planilha(
                    caminho_original,
                    destino_dir,
                    fornecedor
                )

                if not os.path.isfile(caminho_controle):

                    raise FileNotFoundError(
                        "A cópia do Controle não foi criada."
                    )

                log["_controles"][fornecedor] = chave

                log["_caminhos_controles"][fornecedor] = {
                    "chave": chave,
                    "caminho": caminho_controle
                }

                salvar_log(log)

                controles_criados.append(fornecedor)

                print(
                    f"[CONTROLE OK] Cópia criada: {caminho_controle}"
                )

            else:

                print(
                    f"[CONTROLE EXISTENTE] Reutilizando: "
                    f"{caminho_controle}"
                )

            # Atualiza os status utilizando as duas fontes de referência.

            print(
                f"[CRUZAMENTO] Iniciando para {fornecedor}..."
            )

            atualizar_status_controle(
                caminho_controle,
                status_por_cte.get(fornecedor, {}),
                fornecedor,
                ctes_sap,
                caminho_original,
                alteracoes if controle_existe else None
            )

            controles_atualizados.append(fornecedor)

            print(
                f"[CRUZAMENTO OK] Controle salvo para {fornecedor}."
            )

        except Exception as erro:

            print(
                f"[ERRO FORNECEDOR] {fornecedor}: "
                f"{type(erro).__name__}: {erro}"
            )

            erros.append(fornecedor)

        finally:

            data_hora = datetime.now().strftime(
                "%Y-%m-%d %H:%M:%S"
            )

            for alt in alteracoes:

                alt["data"] = data_hora
                alt["fornecedor"] = fornecedor

                log["_alteracoes"].append(alt)

                print(
                    f"[STATUS ALTERADO] {fornecedor} | "
                    f"{alt['aba']} | {alt['cte']}: "
                    f"{alt['de']} --> {alt['para']}"
                )

            salvar_log(log)

    # Resumo da execução.

    print("\n" + "=" * 55)
    print("RESUMO DA AUTOMAÇÃO")
    print("=" * 55)

    print(f"Relatório utilizado: {caminho_relatorio}")
    print(f"Documentos carregados: {total_ctes}")
    print(f"Fornecedores configurados: {len(FORNECEDORES)}")
    print(f"Novos downloads: {len(novos_downloads)}")
    print(f"Downloads reutilizados: {len(ja_baixados)}")
    print(f"Controles criados: {len(controles_criados)}")
    print(f"Controles atualizados: {len(controles_atualizados)}")
    print(f"Sem planilha: {len(sem_planilha)}")
    print(f"Pastas não encontradas: {len(sem_pasta)}")
    print(f"Sem destino: {len(sem_destino)}")
    print(f"Fornecedores com erro: {len(erros)}")

    for titulo, lista in [
        ("Controles criados", controles_criados),
        ("Controles atualizados", controles_atualizados),
        ("Sem destino", sem_destino),
        ("Pastas não encontradas", sem_pasta),
        ("Sem planilha", sem_planilha),
        ("Com erro", erros)
    ]:

        if lista:
            print(f"{titulo}: {', '.join(lista)}")

    print("=" * 55)

    return novos_downloads


if __name__ == "__main__":
    main()
