"""
Automacao simples para preencher o campo "Valor cheio" da aba Pagina1
com base na coluna Mensalidade de uma aba de mensalidades da Rede Decisao.

Fase 1 - Versao tecnica controlada:
    python automacao_valor_cheio.py \
        --escalonamento "TestePython.xlsx" \
        --mensalidades "26.1 - Controle de ajustes no plano de pagamento - Rede Decisão(2).xlsx" \
        --aba-mensalidades "7x - 2705 - 2026"

Fase 2 - Versao operacao:
    python automacao_valor_cheio.py --interface

Depois de validar, empacotar com PyInstaller:
    pyinstaller --onefile --windowed automacao_valor_cheio.py

Dependencia:
    pip install openpyxl

Regra principal:
    Se tiver certeza, preenche. Se tiver duvida, nao preenche e registra no log.

Regra de etapa/serie:
    Infantil: 0 a 1 ano, G1, G2, G3, G4, G5, GA/G2, GB/G3
    Fund I: F1 a F5
    Fund II: F6 a F9
    Medio: M1 a M3

Regra de valor:
    Para cada Unidade + Codent + Etapa + Serie, o script indexa os valores da fonte.
    Se a linha da Pagina1 representar uma serie especifica, usa apenas essa serie.
    Se representar um grupo de series, usa o valor de Mensalidade que mais se repete
    dentro das series selecionadas. Se houver empate ou nenhum valor valido, nao preenche.
"""

from __future__ import annotations

import argparse
import os
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


# =========================
# CONFIGURACOES SIMPLES
# =========================
DEFAULT_ABA_PAGINA = "Página1"
DEFAULT_ABA_MENSALIDADES = "7x - 2705 - 2026"
DEFAULT_SAIDA_DIR = "saida"
DEFAULT_LOGS_DIR = "logs"
DEFAULT_RESULTADOS_DIR = "Automacao_Valor_Cheio_Resultados"

COLUNAS_OBRIGATORIAS = {
    "chave": ["chave"],
    "unidade": ["unidade"],
    "codent": ["codent", " ", "cod escola", "codigo", "codigo escola"],
    "sala": ["sala", "sala ", "turma"],
    "mensalidade": ["mensalidade", "valor cheio"],
}

ETAPAS_PAGINA = {
    "educacao infantil": "Infantil",
    "educação infantil": "Infantil",
    "infantil": "Infantil",
    "fundamental i": "Fund I",
    "fund i": "Fund I",
    "fundamental ii": "Fund II",
    "fund ii": "Fund II",
    "medio": "Médio",
    "médio": "Médio",
    "ensino medio": "Médio",
    "ensino médio": "Médio",
}

SERIES_POR_ETAPA = {
    "Infantil": [0, 1, 2, 3, 4, 5],
    "Fund I": [1, 2, 3, 4, 5],
    "Fund II": [6, 7, 8, 9],
    "Médio": [1, 2, 3],
}


# =========================
# UTILITARIOS DE LOG/PRINT
# =========================
def print_fase(msg: str) -> None:
    agora = datetime.now().strftime("%H:%M:%S")
    print(f"[{agora}] {msg}", flush=True)


def obter_area_de_trabalho() -> Path:
    """Encontra a Area de Trabalho do usuario de forma simples e tolerante.

    No Windows em portugues pode ser "Desktop" ou "Área de Trabalho".
    Se o usuario usa OneDrive, tambem testamos esses caminhos.
    """
    candidatos: List[Path] = []

    userprofile = os.environ.get("USERPROFILE")
    onedrive = os.environ.get("OneDrive") or os.environ.get("ONEDRIVE")

    if userprofile:
        base = Path(userprofile)
        candidatos.extend([
            base / "Desktop",
            base / "Área de Trabalho",
            base / "OneDrive" / "Desktop",
            base / "OneDrive" / "Área de Trabalho",
        ])

    if onedrive:
        base = Path(onedrive)
        candidatos.extend([base / "Desktop", base / "Área de Trabalho"])

    home = Path.home()
    candidatos.extend([
        home / "Desktop",
        home / "Área de Trabalho",
        home / "OneDrive" / "Desktop",
        home / "OneDrive" / "Área de Trabalho",
    ])

    for candidato in candidatos:
        if candidato.exists() and candidato.is_dir():
            return candidato

    # Fallback: se nao encontrar, usa a pasta do usuario.
    return home


def obter_pasta_resultados() -> Path:
    """Pasta unica, facil de encontrar, para saidas e logs."""
    pasta = obter_area_de_trabalho() / DEFAULT_RESULTADOS_DIR
    pasta.mkdir(parents=True, exist_ok=True)
    (pasta / DEFAULT_SAIDA_DIR).mkdir(parents=True, exist_ok=True)
    (pasta / DEFAULT_LOGS_DIR).mkdir(parents=True, exist_ok=True)
    return pasta


def normalizar_texto(valor: Any) -> str:
    if valor is None:
        return ""
    texto = str(valor).strip().lower()
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(ch for ch in texto if not unicodedata.combining(ch))
    texto = re.sub(r"\s+", " ", texto)
    return texto.strip()


def normalizar_unidade(valor: Any) -> str:
    return re.sub(r"[^A-Z0-9]", "", str(valor or "").strip().upper())


def normalizar_codent(valor: Any) -> str:
    if valor is None:
        return ""
    texto = str(valor).strip()
    if texto.endswith(".0"):
        texto = texto[:-2]
    return re.sub(r"[^0-9]", "", texto)


def parse_numero(valor: Any) -> Optional[float]:
    if valor is None or valor == "":
        return None
    if isinstance(valor, (int, float)):
        return round(float(valor), 2)
    texto = str(valor).strip()
    if texto in {"-", "--"}:
        return None
    texto = texto.replace("R$", "").replace(" ", "")
    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")
    try:
        return round(float(Decimal(texto)), 2)
    except (InvalidOperation, ValueError):
        return None


def extrair_periodo(chave: Any, sala: Any) -> Optional[str]:
    chave_txt = str(chave or "").upper().strip()
    sala_norm = normalizar_texto(sala)
    if chave_txt.endswith("M") or "manha" in sala_norm:
        return "Manhã"
    if chave_txt.endswith("T") or "tarde" in sala_norm:
        return "Tarde"
    return None


def classificar_turma_fonte(chave: Any, sala: Any) -> Dict[str, Any]:
    """
    Identifica etapa, serie/grupo e periodo usando primeiro a Chave e depois a Sala.
    Exemplos:
        ACNG1M -> Infantil, serie 1, Manha
        ACNF6T -> Fund II, serie 6, Tarde
        ACNM3M -> Medio, serie 3, Manha
        ACN + 0 a 1 ano - Tarde -> Infantil, serie 0, Tarde
    """
    chave_txt = str(chave or "").upper().strip()
    sala_norm = normalizar_texto(sala)
    combinado = f"{normalizar_texto(chave)} {sala_norm}"
    periodo = extrair_periodo(chave, sala)

    etapa = None
    serie = None
    detalhe = ""

    # Compacto pela chave: ACNG1M, ACNF6T, ACNM3M.
    match = re.search(r"G([1-5])", chave_txt)
    if match:
        etapa = "Infantil"
        serie = int(match.group(1))
        detalhe = "classificado pela chave G1-G5"

    match = re.search(r"F([1-9])", chave_txt)
    if match:
        n = int(match.group(1))
        serie = n
        etapa = "Fund I" if 1 <= n <= 5 else "Fund II"
        detalhe = "classificado pela chave F1-F9"

    match = re.search(r"M([1-3])", chave_txt)
    if match:
        etapa = "Médio"
        serie = int(match.group(1))
        detalhe = "classificado pela chave M1-M3"

    # Infantil 0 a 1 ano costuma vir com chave apenas ACN e sala descritiva.
    if etapa is None and re.search(r"0\s*a\s*1|0\s*e\s*1|bercario|berçario", combinado):
        etapa = "Infantil"
        serie = 0
        detalhe = "classificado pela sala 0 a 1 ano"

    # Multisseriadas de infantil.
    if etapa is None and re.search(r"\bga\s*/\s*g2\b|\bgb\s*/\s*g3\b", combinado):
        etapa = "Infantil"
        serie = 2 if "ga" in combinado else 3
        detalhe = "classificado como infantil multisseriado"

    if etapa is None:
        match = re.search(r"\bg([1-5])\b", combinado)
        if match:
            etapa = "Infantil"
            serie = int(match.group(1))
            detalhe = "classificado pela sala G1-G5"

    # Fallback pela sala descritiva.
    if etapa is None:
        match = re.search(r"\b([1-9])\s*(fund|ano|º|o)\b", combinado)
        if match:
            n = int(match.group(1))
            if 1 <= n <= 5:
                etapa = "Fund I"
                serie = n
                detalhe = "classificado pela sala como Fund I"
            elif 6 <= n <= 9:
                etapa = "Fund II"
                serie = n
                detalhe = "classificado pela sala como Fund II"

    if etapa is None and ("medio" in combinado or "médio" in combinado):
        match = re.search(r"\b([1-3])", combinado)
        etapa = "Médio"
        serie = int(match.group(1)) if match else None
        detalhe = "classificado pela sala como Médio"

    return {
        "etapa": etapa,
        "serie": serie,
        "periodo": periodo,
        "detalhe_classificacao": detalhe,
    }


def classificar_etapa_pagina(valor: Any) -> Optional[str]:
    texto = normalizar_texto(valor)
    for chave, etapa in ETAPAS_PAGINA.items():
        if chave in texto:
            return etapa
    return None


def extrair_series_do_label(label_valor_cheio: Any, etapa: Optional[str]) -> Optional[List[int]]:
    """
    Le o texto da propria linha de Valor cheio.
    Exemplos:
        Valor cheio -> usa todas as series da etapa
        Valor cheio - 6° Ano -> [6]
        Valor cheio - 1° e 2° ano -> [1,2]
        Valor cheio - 3° ano -> [3]
    """
    if etapa is None:
        return None
    texto = normalizar_texto(label_valor_cheio)
    if "valor cheio" not in texto:
        return None

    numeros = [int(n) for n in re.findall(r"\b([0-9])\s*(?:°|º|o|a)?", texto)]

    # Evita confundir o "1" do termo "0 a 1 ano" no destino. Normalmente Pagina1 nao usa esse label,
    # mas mantemos a regra conservadora.
    if not numeros:
        return SERIES_POR_ETAPA.get(etapa, [])[:]

    validos = [n for n in numeros if n in SERIES_POR_ETAPA.get(etapa, [])]
    if validos:
        return sorted(set(validos))
    return SERIES_POR_ETAPA.get(etapa, [])[:]


def chave_base(unidade: Any, codent: Any, etapa: Any) -> Tuple[str, str, str]:
    return (normalizar_unidade(unidade), normalizar_codent(codent), str(etapa or "").strip())


def chave_serie(unidade: Any, codent: Any, etapa: Any, serie: Any) -> Tuple[str, str, str, int]:
    return (normalizar_unidade(unidade), normalizar_codent(codent), str(etapa or "").strip(), int(serie))


def selecionar_valor_por_series(
    indice: Dict[Tuple[str, str, str, int], List[Dict[str, Any]]],
    unidade: Any,
    codent: Any,
    etapa: Any,
    series_desejadas: Sequence[int],
) -> Dict[str, Any]:
    """
    Busca registros por Unidade + Codent + Etapa + Serie.

    Regra operacional:
    - se a Pagina1 pedir uma serie especifica, usa somente aquela serie;
    - se pedir um grupo de series, junta somente as series do grupo e usa a mensalidade modal;
    - se houver empate entre valores modais, nao preenche.
    """
    series_set = set(series_desejadas)
    registros: List[Dict[str, Any]] = []
    series_sem_fonte: List[int] = []

    for serie in sorted(series_set):
        key = chave_serie(unidade, codent, etapa, serie)
        encontrados = indice.get(key, [])
        if encontrados:
            registros.extend(encontrados)
        else:
            series_sem_fonte.append(serie)

    if not registros:
        return {
            "status": "nao_encontrado",
            "mensalidade": None,
            "detalhe": f"Nao ha registros na fonte para Unidade+Codent+Etapa+Series {sorted(series_set)}.",
            "qtd_registros": 0,
            "salas": "",
            "linhas_fonte": "",
            "series_sem_fonte": ", ".join(map(str, series_sem_fonte)),
        }

    contador = Counter(r["mensalidade"] for r in registros)
    mais_comuns = contador.most_common()
    maior_qtd = mais_comuns[0][1]
    candidatos = [valor for valor, qtd in mais_comuns if qtd == maior_qtd]

    salas = "; ".join(str(r.get("sala")) for r in registros[:30])
    linhas = "; ".join(str(r.get("linha_fonte")) for r in registros[:30])
    valores_resumo = "; ".join(f"{valor}: {qtd}x" for valor, qtd in mais_comuns)
    criterio = "serie especifica" if len(series_set) == 1 else "grupo de series/modal"
    alerta_series = ""
    if series_sem_fonte:
        alerta_series = f" Series sem registro na fonte: {series_sem_fonte}."

    if len(candidatos) > 1:
        return {
            "status": "empate_modal",
            "mensalidade": None,
            "detalhe": f"Empate entre mensalidades mais repetidas ({criterio}): {valores_resumo}.{alerta_series} Nao preenchido por seguranca.",
            "qtd_registros": len(registros),
            "salas": salas,
            "linhas_fonte": linhas,
            "series_sem_fonte": ", ".join(map(str, series_sem_fonte)),
        }

    valor = candidatos[0]
    return {
        "status": "ok",
        "mensalidade": valor,
        "detalhe": f"Mensalidade selecionada por {criterio}: {valor} ({maior_qtd} de {len(registros)} registros). Distribuicao: {valores_resumo}.{alerta_series}",
        "qtd_registros": len(registros),
        "salas": salas,
        "linhas_fonte": linhas,
        "series_sem_fonte": ", ".join(map(str, series_sem_fonte)),
    }


# =========================
# LEITURA DA FONTE
# =========================
def encontrar_cabecalho(ws) -> Tuple[int, Dict[str, int]]:
    print_fase("Procurando linha de cabecalho na aba de mensalidades...")
    for row_idx in range(1, min(ws.max_row or 1, 30) + 1):
        headers = {}
        for col_idx in range(1, (ws.max_column or 1) + 1):
            valor = ws.cell(row_idx, col_idx).value
            headers[normalizar_texto(valor)] = col_idx

        mapa = {}
        for campo, opcoes in COLUNAS_OBRIGATORIAS.items():
            for opcao in opcoes:
                opcao_norm = normalizar_texto(opcao)
                if opcao_norm in headers:
                    mapa[campo] = headers[opcao_norm]
                    break

        if all(campo in mapa for campo in COLUNAS_OBRIGATORIAS):
            print_fase(f"Cabecalho encontrado na linha {row_idx}.")
            return row_idx, mapa

    obrigatorias = ", ".join(COLUNAS_OBRIGATORIAS.keys())
    raise ValueError(f"Nao encontrei todas as colunas obrigatorias: {obrigatorias}.")


def carregar_mensalidades(caminho: Path, aba: str) -> Tuple[Dict[Tuple[str, str, str, int], List[Dict[str, Any]]], List[Dict[str, Any]]]:
    print_fase(f"Abrindo fonte de mensalidades: {caminho}")
    wb = load_workbook(caminho, data_only=True, read_only=False)
    if aba not in wb.sheetnames:
        raise ValueError(f"Aba de mensalidades nao encontrada: {aba}. Abas disponiveis: {wb.sheetnames}")

    ws = wb[aba]
    header_row, col = encontrar_cabecalho(ws)

    indice: Dict[Tuple[str, str, str, int], List[Dict[str, Any]]] = defaultdict(list)
    log: List[Dict[str, Any]] = []

    print_fase("Lendo linhas da fonte, extraindo etapa/serie/periodo e validando mensalidades...")
    linhas_lidas = 0
    linhas_validas = 0

    for row_idx in range(header_row + 1, (ws.max_row or header_row) + 1):
        chave_raw = ws.cell(row_idx, col["chave"]).value
        unidade = ws.cell(row_idx, col["unidade"]).value
        codent = ws.cell(row_idx, col["codent"]).value
        sala = ws.cell(row_idx, col["sala"]).value
        mensalidade_raw = ws.cell(row_idx, col["mensalidade"]).value

        if unidade is None and codent is None and sala is None and mensalidade_raw is None and chave_raw is None:
            continue

        linhas_lidas += 1
        mensalidade = parse_numero(mensalidade_raw)
        classificacao = classificar_turma_fonte(chave_raw, sala)
        etapa = classificacao["etapa"]
        serie = classificacao["serie"]
        periodo = classificacao["periodo"]

        base_log = {
            "fase": "leitura_fonte",
            "linha_fonte": row_idx,
            "chave_fonte": chave_raw,
            "unidade": normalizar_unidade(unidade),
            "codent": normalizar_codent(codent),
            "sala": sala,
            "etapa": etapa,
            "serie": serie,
            "periodo": periodo,
            "mensalidade": mensalidade,
            "status": "",
            "detalhe": classificacao.get("detalhe_classificacao", ""),
        }

        if not normalizar_unidade(unidade):
            base_log.update(status="ignorado", detalhe="Unidade vazia")
            log.append(base_log)
            continue
        if not normalizar_codent(codent):
            base_log.update(status="ignorado", detalhe="Codent vazio")
            log.append(base_log)
            continue
        if etapa is None or serie is None:
            base_log.update(status="ignorado", detalhe="Etapa/serie nao classificada pela Chave/Sala")
            log.append(base_log)
            continue
        if mensalidade is None:
            base_log.update(status="ignorado", detalhe="Mensalidade vazia ou nao numerica")
            log.append(base_log)
            continue
        if mensalidade == 0:
            base_log.update(status="mensalidade_zerada", detalhe="Mensalidade zero nao entra no calculo modal")
            log.append(base_log)
            continue

        key = chave_serie(unidade, codent, etapa, serie)
        indice[key].append({
            "linha_fonte": row_idx,
            "chave_fonte": chave_raw,
            "unidade": normalizar_unidade(unidade),
            "codent": normalizar_codent(codent),
            "sala": sala,
            "etapa": etapa,
            "serie": serie,
            "periodo": periodo,
            "mensalidade": mensalidade,
        })
        linhas_validas += 1

    print_fase(f"Linhas lidas na fonte: {linhas_lidas}")
    print_fase(f"Linhas validas para calculo modal: {linhas_validas}")
    print_fase(f"Grupos Unidade+Codent+Etapa+Serie encontrados: {len(indice)}")
    return indice, log


# =========================
# IDENTIFICACAO DA PAGINA1
# =========================
def encontrar_contexto_bloco(ws, row: int, col: int) -> Dict[str, Any]:
    """Busca unidade/codent e etapa acima da celula 'Valor cheio'."""
    etapa = None
    linha_etapa = None
    for r in range(row - 1, max(1, row - 10), -1):
        etapa = classificar_etapa_pagina(ws.cell(r, col).value)
        if etapa:
            linha_etapa = r
            break

    unidade = None
    codent = None
    linha_unidade = None
    for r in range(row - 1, 0, -1):
        bruto_unidade = ws.cell(r, col).value
        possivel_unidade = normalizar_unidade(bruto_unidade)
        possivel_codent = normalizar_codent(ws.cell(r, col + 1).value)

        # Evita confundir linhas de desconto/percentuais com sigla de unidade.
        # Unidade precisa ter letras, normalmente 2 a 5 caracteres, e Codent precisa ter tamanho real.
        unidade_tem_letra = bool(re.search(r"[A-Z]", possivel_unidade))
        unidade_tamanho_ok = 2 <= len(possivel_unidade) <= 6
        codent_tamanho_ok = len(possivel_codent) >= 5

        if possivel_unidade and possivel_codent and unidade_tem_letra and unidade_tamanho_ok and codent_tamanho_ok:
            unidade = possivel_unidade
            codent = possivel_codent
            linha_unidade = r
            break

    series = extrair_series_do_label(ws.cell(row, col).value, etapa)

    return {
        "unidade": unidade,
        "codent": codent,
        "etapa": etapa,
        "series": series,
        "linha_etapa": linha_etapa,
        "linha_unidade": linha_unidade,
    }


def preencher_pagina1(
    caminho_escalonamento: Path,
    aba_pagina: str,
    indice: Dict[Tuple[str, str, str, int], List[Dict[str, Any]]],
    saida: Path,
) -> List[Dict[str, Any]]:
    print_fase(f"Abrindo planilha de escalonamento: {caminho_escalonamento}")
    wb = load_workbook(caminho_escalonamento)
    if aba_pagina not in wb.sheetnames:
        raise ValueError(f"Aba da pagina nao encontrada: {aba_pagina}. Abas disponiveis: {wb.sheetnames}")

    ws = wb[aba_pagina]
    log: List[Dict[str, Any]] = []
    total_valor_cheio = 0
    total_preenchidos = 0

    print_fase("Procurando celulas cujo texto comeca com 'Valor cheio' na Pagina1...")
    for row in range(1, (ws.max_row or 1) + 1):
        for col in range(1, (ws.max_column or 1) + 1):
            label = ws.cell(row, col).value
            label_norm = normalizar_texto(label)
            if not label_norm.startswith("valor cheio"):
                continue

            total_valor_cheio += 1
            target = ws.cell(row, col + 1)
            contexto = encontrar_contexto_bloco(ws, row, col)
            item_log = {
                "fase": "preenchimento_pagina1",
                "aba_pagina": aba_pagina,
                "celula_label": ws.cell(row, col).coordinate,
                "texto_label": label,
                "celula_alvo": target.coordinate,
                "unidade": contexto["unidade"],
                "codent": contexto["codent"],
                "etapa": contexto["etapa"],
                "series_consideradas": ", ".join(map(str, contexto["series"] or [])),
                "linha_etapa": contexto["linha_etapa"],
                "linha_unidade": contexto["linha_unidade"],
                "valor_anterior": target.value,
                "valor_preenchido": None,
                "status": "",
                "detalhe": "",
                "salas_fonte": "",
                "linhas_fonte": "",
                "series_sem_fonte": "",
            }

            print_fase(
                f"Analisando {ws.cell(row, col).coordinate} -> alvo {target.coordinate} | "
                f"Unidade={contexto['unidade']} Codent={contexto['codent']} "
                f"Etapa={contexto['etapa']} Series={contexto['series']}"
            )

            if not contexto["unidade"] or not contexto["codent"] or not contexto["etapa"]:
                item_log.update(status="nao_preenchido", detalhe="Nao foi possivel identificar unidade, codent ou etapa no bloco")
                log.append(item_log)
                print_fase(f"NAO PREENCHIDO {target.coordinate}: contexto incompleto")
                continue

            if not contexto["series"]:
                item_log.update(status="nao_preenchido", detalhe="Nao foi possivel identificar quais series considerar no label/etapa")
                log.append(item_log)
                print_fase(f"NAO PREENCHIDO {target.coordinate}: series nao identificadas")
                continue

            if isinstance(target.value, str) and target.value.startswith("="):
                item_log.update(status="nao_preenchido", detalhe="Celula alvo contem formula; script nao sobrescreve formula")
                log.append(item_log)
                print_fase(f"NAO PREENCHIDO {target.coordinate}: alvo contem formula")
                continue

            resultado = selecionar_valor_por_series(
                indice=indice,
                unidade=contexto["unidade"],
                codent=contexto["codent"],
                etapa=contexto["etapa"],
                series_desejadas=contexto["series"],
            )
            item_log.update(
                status="preenchido" if resultado["status"] == "ok" else resultado["status"],
                detalhe=resultado["detalhe"],
                salas_fonte=resultado.get("salas", ""),
                linhas_fonte=resultado.get("linhas_fonte", ""),
                series_sem_fonte=resultado.get("series_sem_fonte", ""),
            )

            if resultado["status"] != "ok":
                log.append(item_log)
                print_fase(f"NAO PREENCHIDO {target.coordinate}: {resultado['detalhe']}")
                continue

            valor = resultado["mensalidade"]
            target.value = valor
            target.number_format = 'R$ #,##0.00'
            total_preenchidos += 1
            item_log["valor_preenchido"] = valor
            log.append(item_log)
            print_fase(f"PREENCHIDO {target.coordinate}: R$ {valor:,.2f}")

    print_fase(f"Total de linhas 'Valor cheio' encontradas: {total_valor_cheio}")
    print_fase(f"Total preenchido com seguranca: {total_preenchidos}")
    print_fase(f"Salvando nova planilha em: {saida}")
    saida.parent.mkdir(parents=True, exist_ok=True)
    wb.save(saida)
    return log


# =========================
# LOG EM EXCEL
# =========================
def salvar_log(logs: List[Dict[str, Any]], caminho_log: Path) -> None:
    print_fase(f"Gerando log em Excel: {caminho_log}")
    caminho_log.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "log_processamento"

    if not logs:
        logs = [{"status": "sem_registros", "detalhe": "Nenhum evento registrado"}]

    headers: List[str] = []
    for item in logs:
        for k in item.keys():
            if k not in headers:
                headers.append(k)

    ws.append(headers)
    for item in logs:
        ws.append([item.get(h, "") for h in headers])

    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    for col_idx, header in enumerate(headers, start=1):
        max_len = len(str(header))
        for row_idx in range(2, min(ws.max_row, 250) + 1):
            max_len = max(max_len, len(str(ws.cell(row_idx, col_idx).value or "")))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 2, 70)

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"
    wb.save(caminho_log)
    print_fase("Log salvo com sucesso.")


# =========================
# INTERFACE SIMPLES FASE 2
# =========================
def selecionar_aba_mensalidades_interface(root, caminho_mensalidades: Path) -> str:
    """Mostra um select com as abas existentes na planilha de mensalidades."""
    print_fase("Lendo lista de abas da planilha de mensalidades...")
    wb_temp = load_workbook(caminho_mensalidades, read_only=True, data_only=True)
    abas = list(wb_temp.sheetnames)
    wb_temp.close()

    if not abas:
        raise ValueError("A planilha de mensalidades nao possui abas.")

    import tkinter as tk
    from tkinter import ttk

    selecionada = {"valor": None}
    janela = tk.Toplevel(root)
    janela.title("Selecionar aba de mensalidades")
    janela.geometry("520x170")
    janela.resizable(False, False)
    janela.grab_set()

    tk.Label(
        janela,
        text="Selecione a aba que contem as mensalidades:",
        font=("Segoe UI", 10),
    ).pack(pady=(18, 8))

    combo = ttk.Combobox(janela, values=abas, state="readonly", width=58)
    combo.pack(pady=5)

    aba_padrao = DEFAULT_ABA_MENSALIDADES if DEFAULT_ABA_MENSALIDADES in abas else abas[0]
    combo.set(aba_padrao)

    def confirmar() -> None:
        selecionada["valor"] = combo.get()
        janela.destroy()

    def cancelar() -> None:
        selecionada["valor"] = None
        janela.destroy()

    botoes = tk.Frame(janela)
    botoes.pack(pady=18)
    ttk.Button(botoes, text="Processar com esta aba", command=confirmar).pack(side="left", padx=8)
    ttk.Button(botoes, text="Cancelar", command=cancelar).pack(side="left", padx=8)

    janela.protocol("WM_DELETE_WINDOW", cancelar)
    root.wait_window(janela)

    if not selecionada["valor"]:
        raise ValueError("Nenhuma aba de mensalidades selecionada.")

    print_fase(f"Aba selecionada: {selecionada['valor']}")
    return str(selecionada["valor"])


def executar_com_interface() -> Tuple[Path, Path]:
    print_fase("Abrindo interface simples de selecao de arquivos...")
    import tkinter as tk
    from tkinter import filedialog, messagebox

    root = tk.Tk()
    root.withdraw()

    escalonamento = filedialog.askopenfilename(
        title="Selecione a planilha de escalonamento",
        filetypes=[("Excel", "*.xlsx")],
    )
    if not escalonamento:
        raise ValueError("Nenhuma planilha de escalonamento selecionada.")

    mensalidades = filedialog.askopenfilename(
        title="Selecione a planilha fonte de mensalidades",
        filetypes=[("Excel", "*.xlsx")],
    )
    if not mensalidades:
        raise ValueError("Nenhuma planilha de mensalidades selecionada.")

    aba_mensalidades = selecionar_aba_mensalidades_interface(root, Path(mensalidades))

    pasta_resultados = obter_pasta_resultados()
    messagebox.showinfo(
        "Pasta de resultados",
        "Os arquivos prontos e logs serao salvos em:\n"
        f"{pasta_resultados}",
    )

    saida, log = executar_processamento(
        caminho_escalonamento=Path(escalonamento),
        caminho_mensalidades=Path(mensalidades),
        aba_mensalidades=aba_mensalidades,
        aba_pagina=DEFAULT_ABA_PAGINA,
    )

    messagebox.showinfo(
        "Processamento concluido",
        f"Planilha salva em:\n{saida}\n\nLog salvo em:\n{log}",
    )
    return saida, log


# =========================
# ORQUESTRACAO
# =========================
def executar_processamento(
    caminho_escalonamento: Path,
    caminho_mensalidades: Path,
    aba_mensalidades: str,
    aba_pagina: str = DEFAULT_ABA_PAGINA,
    pasta_saida: Optional[Path] = None,
    pasta_logs: Optional[Path] = None,
) -> Tuple[Path, Path]:
    print_fase("INICIO DO PROCESSAMENTO")
    print_fase("Fase 1/7 - Validando caminhos e parametros")

    if not caminho_escalonamento.exists():
        raise FileNotFoundError(f"Planilha de escalonamento nao encontrada: {caminho_escalonamento}")
    if not caminho_mensalidades.exists():
        raise FileNotFoundError(f"Planilha de mensalidades nao encontrada: {caminho_mensalidades}")

    pasta_resultados = obter_pasta_resultados()
    print_fase(f"Pasta de resultados: {pasta_resultados}")
    pasta_saida = pasta_saida or pasta_resultados / DEFAULT_SAIDA_DIR
    pasta_logs = pasta_logs or pasta_resultados / DEFAULT_LOGS_DIR
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    saida = pasta_saida / f"{caminho_escalonamento.stem}_processada_{timestamp}.xlsx"
    caminho_log = pasta_logs / f"log_processamento_{timestamp}.xlsx"

    print_fase("Fase 2/7 - Carregando e validando fonte de mensalidades")
    indice, log_fonte = carregar_mensalidades(caminho_mensalidades, aba_mensalidades)

    print_fase("Fase 3/7 - Abrindo escalonamento e localizando Valor cheio")
    log_preenchimento = preencher_pagina1(caminho_escalonamento, aba_pagina, indice, saida)

    print_fase("Fase 4/7 - Consolidando logs")
    todos_logs: List[Dict[str, Any]] = []
    todos_logs.extend(log_fonte)
    todos_logs.extend(log_preenchimento)

    print_fase("Fase 5/7 - Gerando arquivo de log")
    salvar_log(todos_logs, caminho_log)

    print_fase("Fase 6/7 - Resumo")
    resumo = defaultdict(int)
    for item in todos_logs:
        resumo[item.get("status", "sem_status")] += 1
    for status, qtd in sorted(resumo.items()):
        print_fase(f"Resumo - {status}: {qtd}")

    print_fase("Fase 7/7 - FIM DO PROCESSAMENTO")
    print_fase(f"Planilha processada: {saida}")
    print_fase(f"Log de processamento: {caminho_log}")
    return saida, caminho_log


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Automacao Valor Cheio - Rede Decisao")
    parser.add_argument("--interface", action="store_true", help="Abre interface simples para selecao dos arquivos")
    parser.add_argument("--escalonamento", help="Caminho da planilha de escalonamento")
    parser.add_argument("--mensalidades", help="Caminho da planilha fonte de mensalidades")
    parser.add_argument("--aba-mensalidades", default=DEFAULT_ABA_MENSALIDADES, help="Nome da aba fonte de mensalidades")
    parser.add_argument("--aba-pagina", default=DEFAULT_ABA_PAGINA, help="Nome da aba da planilha de escalonamento")
    parser.add_argument("--saida-dir", default=None, help="Pasta de saida")
    parser.add_argument("--logs-dir", default=None, help="Pasta dos logs")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    try:
        if args.interface:
            executar_com_interface()
            return

        if not args.escalonamento or not args.mensalidades:
            print("ERRO: informe --escalonamento e --mensalidades, ou use --interface.", file=sys.stderr)
            sys.exit(2)

        executar_processamento(
            caminho_escalonamento=Path(args.escalonamento),
            caminho_mensalidades=Path(args.mensalidades),
            aba_mensalidades=args.aba_mensalidades,
            aba_pagina=args.aba_pagina,
            pasta_saida=Path(args.saida_dir) if args.saida_dir else None,
            pasta_logs=Path(args.logs_dir) if args.logs_dir else None,
        )
    except Exception as exc:
        print_fase("ERRO DURANTE O PROCESSAMENTO")
        print_fase(str(exc))
        raise


if __name__ == "__main__":
    main()
