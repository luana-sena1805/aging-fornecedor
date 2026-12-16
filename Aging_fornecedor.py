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


# configuração

# nome das pastas do out + o caminho final de cada fornecedor
FORNECEDORES = {
    "Haidar": (r"C:\Users\320258253\Philips\SCM Brazil Health Systems_Indicadores de Performance - Documentos\Pagamentos\Pagamentos imp\Pendencias\Haidar"),
    "Porto Seco": (r"C:\Users\320258253\Philips\SCM Brazil Health Systems_Indicadores de Performance - Documentos\Pagamentos\Pagamentos imp\Pendencias\Porto Seco"),
    "Nippon": (r'C:\Users\320258253\Philips\SCM Brazil Health Systems_Indicadores de Performance - Documentos\Pagamentos\Pagamentos imp\Pendencias\Nippon'),
    "Teca": (r"C:\Users\320258253\Philips\SCM Brazil Health Systems_Indicadores de Performance - Documentos\Pagamentos\Pagamentos imp\Pendencias\TECA"),
    "Deicmar": (r"C:\Users\320258253\Philips\SCM Brazil Health Systems_Indicadores de Performance - Documentos\Pagamentos\Pagamentos imp\Pendencias\Deicmar"),
    "DHL": (r"C:\Users\320258253\Philips\SCM Brazil Health Systems_Indicadores de Performance - Documentos\Pagamentos\Pagamentos imp\Pendencias\DHL\DHL EXPRESS"),
    "Expeditors": (r"C:\Users\320258253\Philips\SCM Brazil Health Systems_Indicadores de Performance - Documentos\Pagamentos\Pagamentos imp\Pendencias\Expeditors")
}


# Extensoes aceitas
EXTENSOES = (".xlsx", ".xlsm", ".xls", ".xlsb")

# Extensoes que precisam ser convertidas para .xlsx (o openpyxl nao le).
EXTENSOES_CONVERTER = (".xls", ".xlsb")


ARQUIVO_LOG = (
    r"C:\Users\320258253\Philips\SCM Brazil Health Systems_Indicadores de Performance - Documentos\Pagamentos\Pagamentos imp\Pendencias\log_fat\log_downloads.json"
)


# Configuracao das colunas dos fornecedores.
COLUNAS = {
    "Haidar": {
        "fornecedor": "Cliente",
        "cte": "NFSe"
    },

   "Porto Seco": {
       "fornecedor": "Codigo-Lj-Nome do Cliente",
       "cte": "Prf-Numero Parcela"
   },

   "Nippon": {
        'fornecedor': "COMPLEMENTO",
        "cte": "FATURA"
   }

}

# Pasta com os TXT do SAP FBL1N
PASTA_FBL1N = (
    r"C:\Users\320258253\Philips\SCM Brazil Health Systems_Indicadores de Performance - Documentos\One Page Pagamentos\Teste"
)

# Tamanho da fonte do Controle por fornecedor (quem não estiver aqui mantém o original).
TAMANHO_FONTE = {
    "Porto Seco": 10,
}


STATUS_CLEARING = [
    ("1000", "ESTORNO"),
    ("200",  "QUITADO"),   # cobre 2000..., 2002... etc.
    ("202",  "QUITADO"),
    ("120",  "QUITADO"),

]

# Clrng doc. vazio = ainda não compensado.
STATUS_SEM_CLEARING = "POSTADO"

# coloca ! para verificar quais status vieram do fbl1n
PREFIXO_STATUS_FBL1N = "(!)"


# Pasta One Page
PASTA_HISTORICO_ONE_PAGE = (
    r"C:\Users\320258253\Philips\SCM Brazil Health Systems_Indicadores de Performance - Documentos\One Page Pagamentos\Historico"
)


# coluna nome fornecedor
COLUNA_FORNECEDOR_ONE_PAGE = "Q"

# Como o fornecedor aparece escrito na One Page:
NOMES_ONE_PAGE = {
    "Haidar": "Haidar",
    "Porto Seco": "PORTO SECO",
    "Nippon": "NIPPON",
    "Teca": "TECA",
    "Deicmar": "DEICMAR",
    "DHL": "DHL EXPRESS",
    "Expeditors": "EXPEDITORS"
}

# One Page, configurações das tabelas, podm ser afetadas por filtros, caso alguém esteja mechend
ABAS_ONE_PAGE = [
    {"aba": "OSGT View", "cte": "C", "fornecedor": "Q", "status": "P", "linha": 2},
    {"aba": "SAP View",  "cte": "C", "fornecedor": "L", "status": "Q", "linha": 2},
    {"aba": "FINAL",  "cte": "C", "fornecedor": "O", "status": "AW", "linha": 2},
]
COLUNA_CTE_ONE_PAGE = "C"
COLUNA_STATUS_ONE_PAGE = "P"
LINHA_INICIAL_ONE_PAGE = 2

# Controle: configuração de cada fornecedor
CONTROLE = {
    "Haidar": [
        {"aba": "HS TRANSPORTE",  "cte": "M", "status": "P", "linha": 3},
        {"aba": "PH TRANSPORTE",  "cte": "K", "status": "N", "linha": 3}, 
        {"aba": "PH DESPACHO",  "cte": "C", "status": "O", "linha": 3},  
        {"aba": "HS DESPACHO",   "cte": "C", "status": "O", "linha": 3},
        {"aba": "PH IND", "cte": "J", "status": "L", "linha": 3}
    ],
    "Porto Seco": [
        {"aba": None, "cte": "B", "status": "H", "linha": 3},
    ],

    "Nippon": [
        {"aba": None, "cte": ["C", "D"], "status": "G", "linha": 3}
    ],

    "Teca": [
        {"aba": None, "cte": "A", "status": "G", "linha": 2}
    ],

    "Deicmar": [
        {"aba": None, "cte": "E", "status": "O", "linha": 3}
    ],

   
    "DHL": [
        {"aba": None, "cte": "E", "status": "L", "linha": 2,
         "ate_ultima_com_conteudo": True}
    ],

    # J (HAWB) primeiro; se a J estiver vazia, usa a C (Invoice).
    "Expeditors": [
        {"aba": None, "cte": ["J", "C"], "status": "M", "linha": 2}
    ]

}


# controle log

def carregar_log():
    """Carrega o historico de downloads e Controles."""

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
    """Salva o log em JSON."""

    pasta_log = os.path.dirname(ARQUIVO_LOG)

    if pasta_log:
        os.makedirs(pasta_log, exist_ok=True)

    with open(ARQUIVO_LOG, "w", encoding="utf-8") as arquivo:
        json.dump(log, arquivo, ensure_ascii=False, indent=2)


# controle outlook

def indexar_pastas(pasta, indice):

    indice.setdefault(pasta.Name.strip().lower(), pasta)

    for subpasta in pasta.Folders:
        indexar_pastas(subpasta, indice)


def montar_indice(outlook):

    ns = outlook.GetNamespace("MAPI")# entra no ambiente de trabalho do outlook
    indice = {} # me dá uma lista vazia 

    for raiz in ns.Folders:
        indexar_pastas(raiz, indice)

    return indice


# pastas e arquivos

def caminho_livre(caminho):
    """Evita sobrescrever um arquivo existente."""

    base, extensao = os.path.splitext(caminho)
    numero = 1

    while os.path.exists(caminho):
        caminho = f"{base} ({numero}){extensao}"
        numero += 1

    return caminho


def converter_xls_para_xlsx(caminho):
    """Converte um .xls/.xlsb em .xlsx pelo Excel e devolve o novo caminho."""

    if not caminho.lower().endswith(EXTENSOES_CONVERTER):
        return caminho

    novo = caminho_livre(os.path.splitext(caminho)[0] + ".xlsx")

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    try:
        wb = excel.Workbooks.Open(os.path.abspath(caminho))
        wb.SaveAs(os.path.abspath(novo), FileFormat=51)  # 51 = .xlsx
        wb.Close(False)
    finally:
        excel.Quit()

    os.remove(caminho)  # apaga o arquivo baixado
    
    print(f"[CONVERTIDO] {caminho} -> {novo}")

    return novo


def normalizar_nome(valor):
    """Padroniza nomes: minúsculo, sem '_' e sem espaços repetidos."""

    if valor is None:
        return ""

    texto = str(valor).replace("_", " ").casefold()

    return re.sub(r"\s+", " ", texto).strip()

def normalizar_cte(valor):
    """Padroniza o CT-e para permitir a comparação."""

    if valor is None:
        return ""

    texto = str(valor).strip()

    if texto.lower() in ("none", "nan", ""):
        return ""

    # Corrige números armazenados como texto, por exemplo 12345.0.
    if re.fullmatch(r"\d+\.0+", texto):
        texto = texto.split(".")[0]

    # Remove espaços internos.
    texto = re.sub(r"\s+", "", texto)

    
    # Pega só o número do meio e tira os zeros à esquerda -> 165647
    match = re.fullmatch(r"[A-Za-z]+\d*-(\d+)-\d+", texto)
    if match:
        texto = match.group(1).lstrip("0")

    return texto


def juntar_planilhas(caminhos, destino, linha_dados):
    """Junta várias planilhas na primeira, copiando só as linhas de dados."""

    wb_base = load_workbook(caminhos[0])
    ws_base = wb_base.worksheets[0]

    for caminho in caminhos[1:]:
        wb = load_workbook(caminho, data_only=True)
        ws = wb.worksheets[0]

        # Pula o cabeçalho e copia as linhas que têm algum valor.
        for linha in ws.iter_rows(min_row=linha_dados, values_only=True):
            if any(valor is not None for valor in linha):
                ws_base.append(linha)

        wb.close()

    wb_base.save(destino)
    wb_base.close()


# download do arquivo

def baixar_de_pasta(
    pasta,
    destino_dir,
    fornecedor,
    log
):
    """
    Procura o email mais recente com planilha anexada.

    Retorna:
        status, caminho_original, chave_email

    Status:
        novo
        ja_baixado
        sem_planilha
        arquivo_ausente
    """

    os.makedirs(destino_dir, exist_ok=True)

    itens = pasta.Items
    itens.Sort("[ReceivedTime]", True)

    ja_baixados = log.get(fornecedor, [])
    caminhos_baixados = log["_arquivos"]

    for email in itens:

        # 43 = email comum do Outlook.
        if getattr(email, "Class", None) != 43:
            continue

        for anexo in email.Attachments:

            nome = anexo.FileName

            if not nome.lower().endswith(EXTENSOES):
                continue

            chave = (
                f"{email.ReceivedTime:%Y-%m-%d %H:%M:%S}|{nome}"
            )

            # O email ja foi processado anteriormente.
            if chave in ja_baixados:

                caminho_existente = caminhos_baixados.get(chave)

                if (
                    caminho_existente
                    and os.path.isfile(caminho_existente)
                ):
                    return "ja_baixado", caminho_existente, chave

                # Compatibilidade com logs antigos sem caminho registrado.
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

                        return (
                            "ja_baixado",
                            caminho_existente,
                            chave
                        )

                return "arquivo_ausente", None, chave

            # Novo download: pega TODAS as planilhas deste email.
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
                # Varios anexos: converte cada parte para .xlsx antes de
                # juntar (o openpyxl nao le .xls/.xlsb).
                partes = [converter_xls_para_xlsx(p) for p in partes]

                destino = caminho_livre(
                    os.path.join(
                        destino_dir,
                        f"faturamento_{fornecedor}_{data_hoje}.xlsx"
                    )
                )
                linha_dados = CONTROLE[fornecedor][0]["linha"]
                juntar_planilhas(partes, destino, linha_dados)

            # Registra imediatamente o download.
            log.setdefault(fornecedor, []).append(chave)
            log["_arquivos"][chave] = destino
            salvar_log(log)

            return "novo", destino, chave

    return "sem_planilha", None, None


# controle

def copiar_planilha(caminho_origem, destino_dir, fornecedor):
    """Cria uma copia da planilha original com o nome Controle."""

    if not os.path.isfile(caminho_origem): #verifica se a plan existe
        raise FileNotFoundError(
            f"Planilha original nao encontrada: {caminho_origem}"
        )

    os.makedirs(destino_dir, exist_ok=True) #cria a planilha no destino

    data_hoje = datetime.now().strftime("%Y-%m-%d")
    extensao = os.path.splitext(caminho_origem)[1]

    nome_controle = (
        f"Controle_{fornecedor}_{data_hoje}{extensao}"
    )

    caminho_controle = caminho_livre(
        os.path.join(destino_dir, nome_controle)
    )

    shutil.copy2(caminho_origem, caminho_controle)

    print(f"[CONTROLE CRIADO] {caminho_controle}")

    return caminho_controle


# localizando planilha mais recente do onepage

def localizar_one_page():

    if not os.path.isdir(PASTA_HISTORICO_ONE_PAGE):
        raise FileNotFoundError(
            "Pasta Historico da One Page nao encontrada: "
            f"{PASTA_HISTORICO_ONE_PAGE}"
        )

    candidatos = []

    padrao_data = re.compile(r"(\d{4})\.(\d{2})\.(\d{2})")

    for raiz, pastas, arquivos in os.walk(
        PASTA_HISTORICO_ONE_PAGE
    ):

        # Ignora pastas ocultas/sincronizadas temporariamente.
        pastas[:] = [
            pasta for pasta in pastas
            if not pasta.startswith("~$")
        ]

        for arquivo in arquivos:

            if arquivo.startswith("~$"):
                continue

            if not arquivo.lower().endswith((".xlsx", ".xlsm")):
                continue
               

            if "Report One Page Importação".casefold() not in arquivo.casefold():
                continue

            caminho = os.path.join(raiz, arquivo)

            # Prioriza a data presente no nome ou na pasta.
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
            "Nenhum arquivo 'Report One Page Importação' "
            "foi encontrado na pasta Historico."
        )

    # Data do relatorio primeiro; modificacao como desempate.
    candidatos.sort(reverse=True)

    caminho = candidatos[0][2]

    print(f"[ONE PAGE] Relatorio selecionado: {caminho}")

    return caminho


# lê os status do onepage



def ler_aba_one_page(ws, cfg):
    """Lê UMA aba da One Page e devolve {fornecedor: {cte: status}}."""

    resultado = {f: {} for f in NOMES_ONE_PAGE}

    for linha in range(cfg["linha"], ws.max_row + 1):

        cte = normalizar_cte(ws[f"{cfg['cte']}{linha}"].value)
        cte = re.sub(r"^(\d+)-\d+$", r"\1", cte)

        if not cte:
            continue

        nome_linha = normalizar_nome(ws[f"{cfg['fornecedor']}{linha}"].value)

        fornecedor_da_linha = None

        for fornecedor, termo in NOMES_ONE_PAGE.items():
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
            destino[cte] = "Duplicado na One Page"

    return resultado

def carregar_status_one_page(caminho_one_page):
    """Lê os CT-es e status de várias abas da One Page, por fornecedor."""

    if not os.path.isfile(caminho_one_page):
        raise FileNotFoundError(
            f"Arquivo One Page não encontrado: {caminho_one_page}"
        )

    print(f"[ONE PAGE] Lendo arquivo: {caminho_one_page}")

    wb = load_workbook(
        caminho_one_page,
        read_only=False,
        data_only=True
    )

    try:
        status_por_fornecedor = {f: {} for f in NOMES_ONE_PAGE}

        for cfg in ABAS_ONE_PAGE:

            if cfg["aba"] not in wb.sheetnames:
                print(
                    f"  [ABA NÃO ENCONTRADA] {cfg['aba']}. "
                    f"Disponíveis: {wb.sheetnames}"
                )
                continue

            lido = ler_aba_one_page(wb[cfg["aba"]], cfg)
            novos = 0

            for fornecedor, ctes in lido.items():
                destino = status_por_fornecedor[fornecedor]

                for cte, status in ctes.items():
                    # Aba anterior tem prioridade, mas se o status dela
                    # estava vazio, a aba seguinte pode preencher.
                    if cte not in destino or destino[cte] in (None, ""):
                        destino[cte] = status
                        novos += 1

            print(f"  [ABA: {cfg['aba']}] CT-es novos aproveitados: {novos}")

        if not any(status_por_fornecedor.values()):
            raise ValueError(
                "Nenhum CT-e foi encontrado nas abas configuradas "
                "em ABAS_ONE_PAGE."
            )

        for fornecedor, ctes in status_por_fornecedor.items():
            print(f"  {fornecedor}: {len(ctes)} CT-es únicos")

        return status_por_fornecedor

    finally:
        wb.close()


# lê o txt do sap fbl1n

def chave_fbl1n(valor):
    """Padroniza o CT-e para comparar com o TXT: maiúsculo e sem zeros à esquerda."""

    texto = normalizar_cte(valor).upper()

    # No FBL1N a Reference vem como 000394154-1: o "-1" é só o sufixo da
    # nota. Só remove o sufixo quando o que vem antes é numérico, para não
    # estragar referências como PR-RF-47269.
    texto = re.sub(r"^(\d+)-\d+$", r"\1", texto)

    # Zeros à esquerda não contam. A comparação é sempre do número inteiro
    # (dicionário), nunca por trecho: 12637 NÃO casa com 6729212637.
    return texto.lstrip("0")


def listar_txts_fbl1n():
    """Lista só os TXT da pasta cujo nome NÃO tem '-'."""

    if not os.path.isdir(PASTA_FBL1N):
        raise FileNotFoundError(
            f"Pasta dos TXT do FBL1N não encontrada: {PASTA_FBL1N}"
        )

    arquivos = []

    for nome in os.listdir(PASTA_FBL1N):
        base, extensao = os.path.splitext(nome)

        if nome.startswith("~$") or extensao.lower() != ".txt":
            continue

        if "-" in base:
            continue

        arquivos.append(os.path.join(PASTA_FBL1N, nome))

    return sorted(arquivos)


def classificar_clearing(clearing):
    """Converte o número da coluna Clrng doc. no status do FBL1N."""

    numero = "" if clearing is None else str(clearing).strip()

    if not numero:
        return STATUS_SEM_CLEARING

    for prefixo, nome in STATUS_CLEARING:
        if numero.startswith(prefixo):
            return nome

    return f"CLEARING NÃO MAPEADO ({numero})"


def resumir_status_fbl1n(statuses):
    """Junta os status de uma nota que aparece mais de uma vez no FBL1N.

    Se todas as linhas dão o mesmo status (ex.: 120... e 200... são ambos
    QUITADO), fica esse status. Se divergem, avisa em vez de escolher um.
    """

    if len(statuses) == 1:
        return PREFIXO_STATUS_FBL1N + next(iter(statuses))

    return (
        PREFIXO_STATUS_FBL1N
        + "DUPLICADO FBL1N: "
        + " / ".join(sorted(statuses))
    )


def dividir_linha_fbl1n(linha):
    """Quebra uma linha do TXT nas colunas separadas por '|'."""

    return [parte.strip() for parte in linha.strip().strip("|").split("|")]


def carregar_fbl1n():
    """Lê os TXT do FBL1N e devolve {referência: {status, ...}}.

    O TXT usa '|' como separador de colunas. A posição das colunas
    'Reference' e 'Clrng doc.' é descoberta pelo cabeçalho de cada arquivo.
    A Reference (nota fiscal) é a chave; o status vem só do Clrng doc.
    """

    arquivos = listar_txts_fbl1n()

    if not arquivos:
        raise FileNotFoundError(
            "Nenhum TXT sem '-' no nome foi encontrado em "
            f"{PASTA_FBL1N}"
        )

    notas = {}
    linhas_lidas = 0

    for caminho in arquivos:
        print(f"[FBL1N] Lendo: {os.path.basename(caminho)}")

        col_ref = None
        col_clr = None

        with open(caminho, "r", encoding="latin-1") as arquivo:
            for linha in arquivo:

                if "|" not in linha:
                    continue

                partes = dividir_linha_fbl1n(linha)
                nomes = [p.casefold() for p in partes]

                # Linha de cabeçalho: descobre a posição das colunas.
                if "reference" in nomes and any(n.startswith("clrng") for n in nomes):
                    col_ref = nomes.index("reference")
                    col_clr = next(
                        i for i, n in enumerate(nomes) if n.startswith("clrng")
                    )
                    continue

                if col_ref is None or col_ref >= len(partes):
                    continue

                referencia = partes[col_ref]

                # Ignora linhas separadoras (-----) e linhas sem referência.
                if not referencia or set(referencia) <= set("-+="):
                    continue

                clearing = partes[col_clr] if col_clr < len(partes) else ""

                chave = chave_fbl1n(referencia)

                if not chave:
                    continue

                notas.setdefault(chave, set()).add(classificar_clearing(clearing))
                linhas_lidas += 1

    if not notas:
        raise ValueError(
            "Nenhuma linha com as colunas 'Reference' e 'Clrng doc.' "
            f"foi encontrada nos TXT de {PASTA_FBL1N}"
        )

    print(
        f"[FBL1N] {len(arquivos)} arquivo(s), {linhas_lidas} linha(s), "
        f"{len(notas)} nota(s) únicas."
    )

    return notas


# ----------------------------- 10. PARTE III: PREENCHER STATUS ---------------

def formatar_como_tabela(ws, linha_cabecalho, coluna_status):
    """Transforma o intervalo da aba em Tabela do Excel, incluindo a coluna Status."""

    primeira_col = ws.min_column
    ultima_col = max(ws.max_column, coluna_status)
    ultima_linha = ws.max_row

    # Tabela exige cabeçalhos preenchidos e sem repetição.
    vistos = set()

    for col in range(primeira_col, ultima_col + 1):
        celula = ws.cell(row=linha_cabecalho, column=col)
        nome = str(celula.value).strip() if celula.value is not None else ""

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
        # Já existe tabela na aba: só estica para incluir o Status.
        tabela = next(iter(ws.tables.values()))
        tabela.ref = ref
        tabela.tableColumns = []  # o openpyxl recria as colunas ao salvar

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
    """Muda só o tamanho da fonte de todas as células da aba, mantendo o resto do estilo."""

    for linha in ws.iter_rows():
        for celula in linha:
            fonte = copy(celula.font)
            fonte.sz = tamanho
            celula.font = fonte


def achar_coluna_status(ws, config, linha_inicial):
    """Procura um cabeçalho 'Status' que já exista na aba.

    Olha da linha 1 até a primeira linha de dados configurada. Se achar,
    prefere a coluna configurada; senão, usa a primeira coluna que tiver
    o cabeçalho 'Status'.

    Retorna (coluna, linha_do_cabecalho) ou (None, None) se não existir.
    """

    coluna_config = ws[f"{config['status']}1"].column

    for linha in range(1, linha_inicial + 1):

        achadas = [
            coluna
            for coluna in range(1, ws.max_column + 1)
            if normalizar_nome(ws.cell(row=linha, column=coluna).value) == "status"
        ]

        if achadas:
            coluna = coluna_config if coluna_config in achadas else achadas[0]
            return coluna, linha

    return None, None

def achar_coluna_observacao(ws, linha_cabecalho, coluna_status):
    """Procura a coluna 'Observação' no cabeçalho.

    Retorna (coluna, ja_existia). Se não existir, devolve a coluna logo
    depois da última coluna com cabeçalho (se o Status for a última,
    vira a coluna ao lado dele).
    """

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
    """Inclui a coluna nova na tabela ou no filtro que a aba já tem."""

    if ws.tables:
        formatar_como_tabela(ws, linha_cabecalho, coluna_nova)

    elif ws.auto_filter.ref:
        inicio = ws.auto_filter.ref.split(":")[0]
        ws.auto_filter.ref = (
            f"{inicio}:{get_column_letter(coluna_nova)}{ws.max_row}"
        )


def preparar_coluna_observacao(ws, linha_cabecalho, coluna_status, linha_inicial, ultima_linha=None):
    """Acha ou cria a coluna Observação, copiando o visual da coluna Status."""

    if ultima_linha is None:
        ultima_linha = ws.max_row

    coluna_obs, existia = achar_coluna_observacao(
        ws, linha_cabecalho, coluna_status
    )

    if not existia:
        cab_status = ws.cell(row=linha_cabecalho, column=coluna_status)
        cab_obs = ws.cell(row=linha_cabecalho, column=coluna_obs)

        cab_obs.value = "Observação"
        cab_obs._style = copy(cab_status._style)

        ws.column_dimensions[get_column_letter(coluna_obs)].width = 45

        for linha in range(linha_inicial, ultima_linha + 1):
            ws.cell(row=linha, column=coluna_obs)._style = copy(
                ws.cell(row=linha, column=coluna_status)._style
            )

        estender_filtro(ws, linha_cabecalho, coluna_obs)

    return coluna_obs, existia

def ultima_linha_com_conteudo(ws, minimo=1):
    """Devolve a última linha que realmente tem algum valor.

    O ws.max_row do Excel conta linhas em branco que só têm formatação.
    Aqui olhamos só as células existentes, o que é rápido mesmo com
    milhares de linhas vazias.
    """

    ultima = minimo

    for (linha, _coluna), celula in ws._cells.items():
        if celula.value is None or str(celula.value).strip() == "":
            continue

        if linha > ultima:
            ultima = linha

    return ultima


def atualizar_aba(ws, config, status_por_cte, ctes_fbl1n, ws_origem=None, alteracoes=None):
    """Cruza os CT-es de UMA aba com a One Page (e o FBL1N) e escreve o Status.

    - Se a aba já tem coluna Status, usa ela (não cria outra).
    - Se a planilha ORIGINAL tinha uma anotação na coluna Status, a anotação
      vai para a coluna Observação e o status calculado entra no lugar.
    """

    linha_inicial = config["linha"]

    colunas_cte_cfg = config["cte"]

    if isinstance(colunas_cte_cfg, str):
        colunas_cte_cfg = [colunas_cte_cfg]

    colunas_cte = [ws[f"{letra}1"].column for letra in colunas_cte_cfg]

    # ---- Coluna Status: usa a que já existe; só cria se não houver. ----
    coluna_status, linha_cabecalho = achar_coluna_status(
        ws, config, linha_inicial
    )

    criou_coluna = coluna_status is None

    if criou_coluna:
        coluna_status = ws[f"{config['status']}1"].column
        linha_cabecalho = linha_inicial - 1

        celula_cabecalho = ws.cell(row=linha_cabecalho, column=coluna_status)

        if celula_cabecalho.value is None or str(celula_cabecalho.value).strip() == "":
            celula_cabecalho.value = "Status"
    else:
        linha_inicial = linha_cabecalho + 1

    # Por padrão lê até o fim da aba. Nas configurações com
    # "ate_ultima_com_conteudo" (DHL), para na última linha preenchida.
    ultima_linha = ws.max_row

    if config.get("ate_ultima_com_conteudo"):
        ultima_linha = ultima_linha_com_conteudo(ws, linha_inicial)
        print(
            f"    Última linha com conteúdo: {ultima_linha} "
            f"(o Excel reporta {ws.max_row})"
        )

    coluna_obs = None
    obs_existia = False

    encontrados = 0
    no_fbl1n = 0
    nao_encontrados = 0
    sem_cte = 0
    duplicados = 0
    status_vazios = 0
    notas_movidas = 0

    for linha in range(linha_inicial, ultima_linha + 1):

        candidatos = []

        for coluna in colunas_cte:
            valor = normalizar_cte(ws.cell(row=linha, column=coluna).value)

            if valor:
                candidatos.append(valor)

        if not candidatos:
            sem_cte += 1
            continue

        # ---- Anotação de origem (lida da planilha ORIGINAL baixada) ----
        # Comparar com o original evita confundir anotação com um status
        # que o próprio script escreveu em execuções anteriores.
        nota_origem = ""

        if ws_origem is not None and not criou_coluna:
            valor_origem = ws_origem.cell(row=linha, column=coluna_status).value

            if (
                valor_origem is not None
                and normalizar_nome(valor_origem) not in ("", "status")
            ):
                nota_origem = str(valor_origem).strip()

        if nota_origem:

            if coluna_obs is None:
                coluna_obs, obs_existia = preparar_coluna_observacao(
                    ws, linha_cabecalho, coluna_status, linha_inicial,
                    ultima_linha
                )

            texto = f"Status de origem: {nota_origem}"

            # Se o original já tinha texto nessa coluna de observação,
            # mantém o texto e acrescenta a anotação.
            obs_antiga = (
                ws_origem.cell(row=linha, column=coluna_obs).value
                if obs_existia
                else None
            )

            if obs_antiga is not None and str(obs_antiga).strip():
                texto = f"{str(obs_antiga).strip()} | {texto}"

            ws.cell(row=linha, column=coluna_obs).value = texto
            notas_movidas += 1

        # ---- Cruzamento com One Page / FBL1N ----
        cte_achado = next(
            (c for c in candidatos if c in status_por_cte),
            None
        )

        if cte_achado is None:
            # Não achou na One Page: pesquisa na coluna Reference do FBL1N
            # e define o status pelo Clrng doc. (ctes_fbl1n é um dict
            # {referência: {status, ...}}).
            status_fbl1n = None

            for c in candidatos:
                chave = chave_fbl1n(c)

                if chave and chave in ctes_fbl1n:
                    status_fbl1n = resumir_status_fbl1n(ctes_fbl1n[chave])
                    break

            if status_fbl1n is not None:
                status = status_fbl1n
                no_fbl1n += 1
            else:
                status = "Não encontrado"
                nao_encontrados += 1
        else:
            status = status_por_cte[cte_achado]

            if status == "Duplicado na One Page":
                duplicados += 1
            elif status is None or str(status).strip() == "":
                status = "Status vazio na One Page"
                status_vazios += 1
            else:
                encontrados += 1

        # ---- Registra mudança de status (ANTES de gravar o novo) ----
        if alteracoes is not None:

            antigo = ws.cell(row=linha, column=coluna_status).value
            antigo_txt = "" if antigo is None else str(antigo).strip()
            novo_txt = "" if status is None else str(status).strip()

            if antigo_txt != novo_txt:
                alteracoes.append({
                    "aba": ws.title,
                    "linha": linha,
                    "cte": candidatos[0],
                    "de": antigo_txt or "(vazio)",
                    "para": novo_txt or "(vazio)",
                })

        ws.cell(row=linha, column=coluna_status).value = status

    # Só formata como tabela se a coluna Status foi criada agora e a aba
    # ainda não tem filtro próprio.
    if criou_coluna and not ws.auto_filter.ref:
        formatar_como_tabela(ws, linha_cabecalho, coluna_status)

    print(
        f"  [ABA: {ws.title}]\n"
        f"    Coluna Status: {'criada' if criou_coluna else 'já existia'}\n"
        f"    CT-es encontrados: {encontrados}\n"
        f"    Encontrados no SAP FBL1N: {no_fbl1n}\n"
        f"    Não encontrados: {nao_encontrados}\n"
        f"    Duplicados na One Page: {duplicados}\n"
        f"    Com status vazio: {status_vazios}\n"
        f"    Anotações de origem movidas para Observação: {notas_movidas}\n"
        f"    Linhas sem CT-e: {sem_cte}"
    )

    # Debug: confere os primeiros CT-es lidos nessa aba.
    for l in range(linha_inicial, linha_inicial + 3):
        for coluna in colunas_cte:
            bruto = ws.cell(row=l, column=coluna).value
            print("    Controle:", repr(bruto), "->", repr(normalizar_cte(bruto)))

def atualizar_status_controle(
    caminho_controle,
    status_por_cte,
    fornecedor,
    ctes_fbl1n,
    caminho_original=None,
    alteracoes=None

):
    """Cruza os CT-es de todas as abas do Controle com a One Page e o FBL1N."""

    if not os.path.isfile(caminho_controle):
        raise FileNotFoundError(
            f"Controle não encontrado: {caminho_controle}"
        )

    if fornecedor not in CONTROLE:
        raise KeyError(
            f"Fornecedor '{fornecedor}' não cadastrado no dicionário CONTROLE."
        )

    extensao = os.path.splitext(caminho_controle)[1].lower()

    wb = load_workbook(
        caminho_controle,
        keep_vba=(extensao == ".xlsm")
    )

    # Planilha original baixada (só leitura): fonte das anotações de origem.
    wb_origem = None

    if caminho_original and os.path.isfile(caminho_original):
        wb_origem = load_workbook(caminho_original, data_only=True)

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
                if wb_origem is not None and ws.title in wb_origem.sheetnames
                else None
            )

            atualizar_aba(
                ws, config, status_por_cte, ctes_fbl1n, ws_origem, alteracoes
            )

            if fornecedor in TAMANHO_FONTE:
                aplicar_tamanho_fonte(ws, TAMANHO_FONTE[fornecedor])

        wb.save(caminho_controle)

        print(f"[CRUZAMENTO CONCLUÍDO] {fornecedor} | Salvo: {caminho_controle}")

        if abas_ausentes:
            raise ValueError(
                f"Abas não encontradas no Controle: {', '.join(abas_ausentes)}. "
                f"Abas disponíveis: {wb.sheetnames}"
            )

    finally:
        wb.close()

        if wb_origem is not None:
            wb_origem.close()


# ----------------------------- 11. PROGRAMA PRINCIPAL ------------------------

def main():
 
    outlook = win32com.client.Dispatch("Outlook.Application")
    indice = montar_indice(outlook)
 
    log = carregar_log()
 
    # Mantém a estrutura dos logs anteriores.
    log.setdefault("_controles", {})
    log.setdefault("_arquivos", {})
    log.setdefault("_caminhos_controles", {})
 
    # ============================================================
    # PARTE I: LOCALIZAR E LER A ONE PAGE
    # ============================================================
 
    try:
        caminho_one_page = localizar_one_page()
 
        status_por_cte = carregar_status_one_page(
            caminho_one_page
        )
 
        # O dicionário externo nunca fica vazio (tem uma chave por
        # fornecedor), então checa os dicionários internos.
        if not any(status_por_cte.values()):
            raise ValueError(
                "A One Page foi localizada, mas nenhum CT-e foi carregado."
            )
 
        total_ctes = sum(len(v) for v in status_por_cte.values())
 
        print(
            f"[ONE PAGE OK] {total_ctes} CT-es carregados."
        )
 
    except Exception as erro:
        print(
            f"[ERRO ONE PAGE] {type(erro).__name__}: {erro}"
        )
        print(
            "[CANCELADO] A automação foi interrompida para evitar "
            "criar ou atualizar Controles sem os dados da One Page."
        )
        return []

    # ============================================================
    # PARTE I-B: LER OS TXT DO SAP FBL1N
    # ============================================================

    try:
        ctes_fbl1n = carregar_fbl1n()

    except Exception as erro:
        print(
            f"[ERRO FBL1N] {type(erro).__name__}: {erro}"
        )
        print(
            "[CANCELADO] A automação foi interrompida para não marcar "
            "CT-es como 'Não encontrado' sem ler o FBL1N."
        )
        return []
 
    # ============================================================
    # PARTE II: CONTADORES DA EXECUÇÃO
    # ============================================================

    novos_downloads = []
    ja_baixados = []
    controles_criados = []
    controles_atualizados = []
    sem_planilha = []
    sem_pasta = []
    sem_destino = []
    erros = []
 
    # ============================================================
    # PARTE III: PROCESSAR CADA FORNECEDOR
    # ============================================================
 
    for fornecedor, destino_dir in FORNECEDORES.items():
 
        print(f"\n{'=' * 55}")
        print(f"FORNECEDOR: {fornecedor}")
        print(f"{'=' * 55}")

        alteracoes = []
 
        if not destino_dir:
            print(f"[SEM DESTINO] {fornecedor}")
            sem_destino.append(fornecedor)
            continue
 
        pasta = indice.get(fornecedor.strip().lower())
 
        if pasta is None:
            print(
                f"[SEM PASTA OUTLOOK] Não encontrei a pasta "
                f"'{fornecedor}' no Outlook."
            )
            sem_pasta.append(fornecedor)
            continue
 
        try:
            # ----------------------------------------------------
            # ETAPA 1: BAIXAR OU RECUPERAR A PLANILHA ORIGINAL
            # ----------------------------------------------------
 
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
                    f"[ERRO DOWNLOAD] Arquivo registrado no log "
                    f"não encontrado para {fornecedor}."
                )
                erros.append(fornecedor)
                continue
 
            if not caminho_original or not os.path.isfile(caminho_original):
                raise FileNotFoundError(
                    f"A planilha original não existe: {caminho_original}"
                )

            # Se a planilha veio em .xls ou .xlsb, converte para .xlsx
            # (o openpyxl não lê esses formatos) e atualiza o caminho
            # registrado no log.
            if caminho_original.lower().endswith(EXTENSOES_CONVERTER):
                caminho_original = converter_xls_para_xlsx(caminho_original)
                log["_arquivos"][chave] = caminho_original
                salvar_log(log)
 
            if status_download == "novo":
                print(f"[NOVO DOWNLOAD] {caminho_original}")
                novos_downloads.append(fornecedor)
            else:
                print(f"[DOWNLOAD REUTILIZADO] {caminho_original}")
                ja_baixados.append(fornecedor)
 
            # ----------------------------------------------------
            # ETAPA 2: LOCALIZAR OU CRIAR A CÓPIA DO CONTROLE
            # ----------------------------------------------------
 
            registro_controle = log["_caminhos_controles"].get(
                fornecedor, {}
            )
 
            # Compatibilidade com registros antigos.
            if isinstance(registro_controle, str):
                registro_controle = {
                    "chave": log["_controles"].get(fornecedor),
                    "caminho": registro_controle
                }
 
            mesmo_email = (
                registro_controle.get("chave") == chave
            )
 
            caminho_controle = registro_controle.get("caminho")
 
            # Um Controle em .xls/.xlsb (de uma rodada anterior com erro)
            # não pode ser reutilizado: cria-se um novo em .xlsx.
            controle_existe = (
                mesmo_email
                and caminho_controle
                and os.path.isfile(caminho_controle)
                and not caminho_controle.lower().endswith(EXTENSOES_CONVERTER)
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
 
            # ----------------------------------------------------
            # ETAPA 3: CRUZAR OS CT-ES E PREENCHER O STATUS
            # ----------------------------------------------------
 
            print(
                f"[CRUZAMENTO] Iniciando para {fornecedor}..."
            )
 
            # Passa só os CT-es do fornecedor atual (One Page)
            # e o conjunto de CT-es lidos dos TXT do FBL1N.
            atualizar_status_controle(
               caminho_controle,
               status_por_cte.get(fornecedor, {}),
               fornecedor,
               ctes_fbl1n,
               caminho_original,
               alteracoes if controle_existe else None
               )
 
            # Só chega aqui se a função anterior não lançou erro.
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
            data_hora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            for alt in alteracoes:
                alt["data"] = data_hora
                alt["fornecedor"] = fornecedor
                log["_alteracoes"].append(alt)

                print(
                    f"[STATUS ALTERADO] {fornecedor} | {alt['aba']} | "
                    f"{alt['cte']}: {alt['de']} --> {alt['para']}"
                )

            salvar_log(log)
 
    # ============================================================
    # PARTE IV: RESUMO FINAL
    # ============================================================
 
    print("\n" + "=" * 55)
    print("RESUMO DA AUTOMAÇÃO")
    print("=" * 55)
 
    print(f"One Page utilizada: {caminho_one_page}")
    print(f"CT-es carregados da One Page: {total_ctes}")
    print(f"Fornecedores configurados: {len(FORNECEDORES)}")
    print(f"Novos downloads: {len(novos_downloads)}")
    print(f"Downloads reutilizados: {len(ja_baixados)}")
    print(f"Controles criados: {len(controles_criados)}")
    print(f"Controles atualizados: {len(controles_atualizados)}")
    print(f"Sem planilha: {len(sem_planilha)}")
    print(f"Pastas Outlook não encontradas: {len(sem_pasta)}")
    print(f"Sem destino: {len(sem_destino)}")
    print(f"Fornecedores com erro: {len(erros)}")
 
    for titulo, lista in [
        ("Controles criados", controles_criados),
        ("Controles atualizados", controles_atualizados),
        ("Sem destino", sem_destino),
        ("Pastas Outlook não encontradas", sem_pasta),
        ("Sem planilha", sem_planilha),
        ("Com erro", erros)
    ]:
        if lista:
            print(f"{titulo}: {', '.join(lista)}")
 
    print("=" * 55)
 
    return novos_downloads
 
 
if __name__ == "__main__":
    main()
