# -*- coding: utf-8 -*-
"""
InterpretadorFerias
===================

Analisa os períodos aquisitivos de férias dos servidores, cruza com faltas e
licenças/afastamentos e gera o relatório consolidado ``Relatorio.xlsx``.

Uso (Windows):
    python src\\main.py "C:\\caminho\\para\\Pasta_Processamento"

A pasta informada deve conter (e o relatório será gravado nela):
    Servidores.xlsx   -> matrícula (A), nome (B), período aquisitivo (D)
    Faltas.xlsx       -> faltas mensais em blocos por servidor (chave: NOME)
    Licencas.xlsx     -> licenças/afastamentos com datas (chave: NOME)
    Relatorio.xlsx    -> gerado pelo programa

Nenhum arquivo de entrada é modificado.
"""
from __future__ import annotations

import argparse
import calendar
from copy import copy
import math
import re
import sys
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Set, Tuple

from openpyxl import load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------
# Constantes e configuração
# --------------------------------------------------------------------------
ARQ_SERVIDORES = "Servidores.xlsx"
ARQ_FALTAS = "Faltas.xlsx"
ARQ_LICENCAS = "Licencas.xlsx"
ARQ_RELATORIO = "Relatorio.xlsx"

LIMITE_AUXILIO_DOENCA = 181  # dias (>= -> destaque verde na coluna H)

CAT_ACOMPANHAMENTO = "acompanhamento"
CAT_LSR = "lsr"
CAT_CARGO_DESATIVADO = "cargo_desativado"
CAT_AUXILIO_DOENCA = "auxilio_doenca"

# Classificação dos tipos de licença EXATAMENTE como aparecem em Licencas.xlsx
# (comparação sem acentos / maiúsculas / ponto final). Qualquer tipo que não
# esteja aqui NÃO entra no relatório e é listado na aba "Inconsistências".
# Para reclassificar um tipo, basta incluí-lo/movê-lo neste dicionário.
_TIPOS_LICENCA_BRUTO: Dict[str, str] = {
    "Auxilio doença, por período superior a 15 dias - INSTITUTO": CAT_AUXILIO_DOENCA,
    "Auxilio doença, por período igual ou inferior a 15 dias.": CAT_AUXILIO_DOENCA,
    "Licença para acompanhamento de conjuge": CAT_ACOMPANHAMENTO,
    "Licença por Motivo de Doença em Pessoa da Família.": CAT_ACOMPANHAMENTO,
    "Licença por Motivo de Doença em Pessoa da Família 50%": CAT_ACOMPANHAMENTO,
    "Licença por Motivo de Doença em Pessoa da Família Sem Vencimentos": CAT_LSR,
    "Licença sem vencimentos.": CAT_LSR,
    "Cargo Desativado": CAT_CARGO_DESATIVADO,
}

# Correções manuais de nome -> matrícula (Faltas.xlsx / Licencas.xlsx não têm
# matrícula). Chave: nome já normalizado (MAIÚSCULAS, sem acentos, 1 espaço).
# Exemplo: "LOULCIVIAENIRAA ANDRADE MIRANDA MATUCK": 1584
ALIAS_NOMES: Dict[str, int] = {}

MESES = ["JAN", "FEV", "MAR", "ABR", "MAI", "JUN",
         "JUL", "AGO", "SET", "OUT", "NOV", "DEZ"]

RE_PERIODO = re.compile(
    r"(\d{2})[./](\d{2})[./](\d{4})\s+a\s+(\d{2})[./](\d{2})[./](\d{4})",
    re.IGNORECASE,
)
# =IF(D2="","",TRUNC(D2/$C$1))  ou  =IF(D2="",1.0,TRUNC(D2/$C$1)+1.0)
RE_FORMULA_DIAS = re.compile(
    r'^=IF\(\s*\$?([A-Z]+)\$?(\d+)\s*=\s*"",\s*(""|\d+(?:\.\d+)?)\s*,\s*'
    r"TRUNC\(\s*\$?\1\$?\2\s*/\s*\$?([A-Z]+)\$?(\d+)\s*\)\s*"
    r"(?:\+\s*(\d+(?:\.\d+)?))?\s*\)\s*$",
    re.IGNORECASE,
)
RE_REFERENCIA_CELULA = re.compile(r"^=\s*\$?([A-Z]+)\$?(\d+)\s*$", re.IGNORECASE)


class ErroProcessamento(Exception):
    """Erro fatal: interrompe a execução com mensagem clara."""


# --------------------------------------------------------------------------
# Estruturas de dados
# --------------------------------------------------------------------------
@dataclass
class Servidor:
    linha: int
    matricula: int
    nome: str
    inicio: date
    fim: date

    @property
    def periodo_texto(self) -> str:
        return f"{self.inicio:%d.%m.%Y} a {self.fim:%d.%m.%Y}"


@dataclass
class RegistroLicenca:
    linha: int
    nome: str
    tipo: str
    inicio: date
    fim: date


@dataclass
class Grupo:
    """Registros de uma mesma pessoa (identificada pelo nome) numa planilha."""
    nome: str
    linha: int
    itens: List[Any] = field(default_factory=list)
    matricula: Optional[int] = None


@dataclass
class Inconsistencia:
    nivel: str  # ERRO | AVISO | INFO
    arquivo: str
    linha: Optional[int]
    matricula: Optional[int]
    nome: str
    mensagem: str


class Diario:
    """Coleta todas as inconsistências para exibir e gravar no relatório."""

    def __init__(self) -> None:
        self.itens: List[Inconsistencia] = []

    def _add(self, nivel, arquivo, linha, matricula, nome, mensagem) -> None:
        self.itens.append(Inconsistencia(nivel, arquivo, linha, matricula, nome or "", mensagem))

    def erro(self, arquivo, mensagem, linha=None, matricula=None, nome="") -> None:
        self._add("ERRO", arquivo, linha, matricula, nome, mensagem)

    def aviso(self, arquivo, mensagem, linha=None, matricula=None, nome="") -> None:
        self._add("AVISO", arquivo, linha, matricula, nome, mensagem)

    def info(self, arquivo, mensagem, linha=None, matricula=None, nome="") -> None:
        self._add("INFO", arquivo, linha, matricula, nome, mensagem)

    def contar(self, nivel: str) -> int:
        return sum(1 for i in self.itens if i.nivel == nivel)


# --------------------------------------------------------------------------
# Utilitários
# --------------------------------------------------------------------------
def normalizar_texto(valor: Any) -> str:
    """MAIÚSCULAS, sem acentos, espaços colapsados."""
    if valor is None:
        return ""
    texto = unicodedata.normalize("NFD", str(valor))
    texto = "".join(c for c in texto if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", texto).strip().upper()


def normalizar_tipo(valor: Any) -> str:
    return normalizar_texto(valor).rstrip(". ")


TIPOS_LICENCA: Dict[str, str] = {normalizar_tipo(k): v for k, v in _TIPOS_LICENCA_BRUTO.items()}


def normalizar_matricula(valor: Any) -> Optional[int]:
    """Matrícula = somente dígitos. Retorna int ou None se inválida."""
    if valor is None or isinstance(valor, bool):
        return None
    if isinstance(valor, int):
        return valor if valor >= 0 else None
    if isinstance(valor, float):
        return int(valor) if valor.is_integer() and valor >= 0 else None
    texto = str(valor).strip()
    if re.fullmatch(r"\d+", texto):
        return int(texto)
    if re.fullmatch(r"\d+\.0+", texto):
        return int(texto.split(".")[0])
    return None


def converter_data(valor: Any) -> date:
    """Converte célula do Excel (datetime/date/texto) em date. ValueError se inválida."""
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    if isinstance(valor, str):
        texto = valor.strip()
        for padrao in ("%d/%m/%Y", "%d.%m.%Y", "%d-%m-%Y", "%Y-%m-%d"):
            try:
                return datetime.strptime(texto, padrao).date()
            except ValueError:
                continue
    raise ValueError(f"data inválida: {valor!r}")


def _texto(valor: Any) -> str:
    return "" if valor is None else str(valor).strip()


def _contem(valor: Any, trecho: str) -> bool:
    return trecho in normalizar_texto(valor)


def abrir_planilha(caminho: Path, data_only: bool = True, read_only: bool = False):
    try:
        return load_workbook(caminho, data_only=data_only, read_only=read_only)
    except PermissionError:
        raise ErroProcessamento(
            f"Sem permissão para ler '{caminho.name}'. O arquivo pode estar bloqueado ou aberto em outro programa."
        )
    except Exception as exc:  # arquivo corrompido, formato inválido etc.
        raise ErroProcessamento(f"Não foi possível abrir '{caminho.name}': {exc}")


def _localizar_aba(wb, predicado, arquivo: str, descricao: str):
    for ws in wb.worksheets:
        if predicado(ws):
            return ws
    raise ErroProcessamento(
        f"'{arquivo}': nenhuma aba com a estrutura esperada ({descricao}). Abas existentes: {wb.sheetnames}"
    )


# --------------------------------------------------------------------------
# 1. Validação inicial
# --------------------------------------------------------------------------
def validar_entrada(folder_arg: Optional[str]) -> Tuple[Path, Dict[str, Path]]:
    if folder_arg is None or not folder_arg.strip():
        raise ErroProcessamento('Nenhuma pasta informada. Uso: python src\\main.py "<pasta>"')
    # strip('"') evita o problema de "C:\pasta\" no Windows (a barra escapa a aspa)
    pasta = Path(folder_arg.strip().strip('"')).expanduser()
    if not pasta.exists():
        raise ErroProcessamento(f"O caminho informado não existe: {pasta}")
    if not pasta.is_dir():
        raise ErroProcessamento(f"O caminho informado não é uma pasta: {pasta}")

    caminhos = {n: pasta / n for n in (ARQ_SERVIDORES, ARQ_FALTAS, ARQ_LICENCAS)}
    if not caminhos[ARQ_SERVIDORES].is_file():
        raise ErroProcessamento(
            f"Arquivo obrigatório não encontrado em '{pasta}': {ARQ_SERVIDORES}"
        )
    # A planilha de servidores é obrigatória; faltas e licenças são opcionais.
    for caminho in caminhos.values():
        if caminho.is_file():  # testa se abre quando existe
            abrir_planilha(caminho, read_only=True).close()
    return pasta, caminhos


# --------------------------------------------------------------------------
# 2. Servidores.xlsx
# --------------------------------------------------------------------------
def interpretar_periodo_aquisitivo(texto: Any) -> Tuple[date, date]:
    """'01.04.2001 a 31.03.2002' -> (date(2001,4,1), date(2002,3,31)). ValueError se inválido."""
    bruto = _texto(texto)
    casados = list(RE_PERIODO.finditer(bruto))
    if len(casados) != 1 or re.sub(RE_PERIODO, "", bruto).strip(" ;\t\r\n()"):
        casado = None
    else:
        casado = casados[0]
    if not casado:
        raise ValueError(f"formato de período inválido: {_texto(texto)!r} (esperado 'dd.mm.aaaa a dd.mm.aaaa')")
    d1, m1, a1, d2, m2, a2 = (int(x) for x in casado.groups())
    try:
        inicio, fim = date(a1, m1, d1), date(a2, m2, d2)
    except ValueError:
        raise ValueError(f"data inexistente no período: {_texto(texto)!r}")
    if inicio > fim:
        raise ValueError(f"data inicial posterior à final: {_texto(texto)!r}")
    return inicio, fim


def interpretar_periodos_aquisitivos(texto: Any) -> List[Tuple[date, date]]:
    """Lê uma ou mais faixas aquisitivas separadas por ponto e vírgula.

    Também aceita a anotação ``(Incompleto)`` após uma faixa, como emitido
    pelo Auto Férias no modo levantamento.
    """
    bruto = _texto(texto)
    casados = list(RE_PERIODO.finditer(bruto))
    if not casados:
        raise ValueError(f"formato de período inválido: {bruto!r}")
    restante = RE_PERIODO.sub("", bruto)
    restante = re.sub(r"\(\s*INCOMPLETO\s*\)", "", restante, flags=re.IGNORECASE)
    if restante.strip(" ;\t\r\n"):
        raise ValueError(f"conteúdo inesperado entre períodos: {restante.strip()!r}")
    periodos = []
    for casado in casados:
        partes = tuple(int(x) for x in casado.groups())
        d1, m1, a1, d2, m2, a2 = partes
        try:
            inicio, fim = date(a1, m1, d1), date(a2, m2, d2)
        except ValueError:
            raise ValueError(f"data inexistente no período: {casado.group()!r}")
        if inicio > fim:
            raise ValueError(f"data inicial posterior à final: {casado.group()!r}")
        periodos.append((inicio, fim))
    return periodos


def ler_servidores(caminho: Path, diario: Diario) -> Tuple[List[Servidor], Dict[str, Dict[str, Any]]]:
    """Retorna (lista de servidores/períodos, índice nome_normalizado -> {nome, matriculas})."""
    wb = abrir_planilha(caminho, data_only=True)
    ws = _localizar_aba(wb, lambda w: _contem(w.cell(1, 1).value, "MAT"), caminho.name,
                        "cabeçalho 'MAT.' na célula A1")
    for coluna, trecho, rotulo in ((1, "MAT", "Matrícula (A)"), (2, "NOME", "Nome (B)"),
                                   (4, "AQUISITIVO", "Período aquisitivo (D)")):
        if not _contem(ws.cell(1, coluna).value, trecho):
            raise ErroProcessamento(
                f"'{caminho.name}', aba '{ws.title}': coluna {rotulo} não encontrada "
                f"(cabeçalho atual: {_texto(ws.cell(1, coluna).value)!r})."
            )

    servidores: List[Servidor] = []
    indice: Dict[str, Dict[str, Any]] = {}
    nomes_por_matricula: Dict[int, str] = {}

    for linha, row in enumerate(ws.iter_rows(min_row=2, max_col=5, values_only=True), start=2):
        bruto_mat, bruto_nome, _, bruto_periodo, observacao = row
        if bruto_mat is None and bruto_nome is None and bruto_periodo is None:
            continue  # linha em branco
        nome = _texto(bruto_nome)
        matricula = normalizar_matricula(bruto_mat)
        if matricula is None:
            diario.erro(caminho.name, f"Matrícula inválida: {bruto_mat!r}. Linha ignorada.", linha, None, nome)
            continue
        if not nome:
            diario.erro(caminho.name, "Nome ausente. Linha ignorada.", linha, matricula)
            continue
        try:
            periodos = interpretar_periodos_aquisitivos(bruto_periodo)
        except ValueError as exc:
            diario.erro(caminho.name, f"Período aquisitivo inválido ({exc}). Linha ignorada.", linha, matricula, nome)
            continue
        if _contem(observacao, "INCOMPLET"):
            diario.aviso(caminho.name, f"Observação na planilha: {_texto(observacao)!r}.", linha, matricula, nome)
        if nomes_por_matricula.setdefault(matricula, nome) != nome:
            diario.aviso(caminho.name, f"Matrícula com nomes diferentes ({nomes_por_matricula[matricula]!r} e {nome!r}).",
                         linha, matricula, nome)
        for inicio, fim in periodos:
            servidores.append(Servidor(linha, matricula, nome, inicio, fim))
        entrada = indice.setdefault(normalizar_texto(nome), {"nome": nome, "matriculas": set()})
        entrada["matriculas"].add(matricula)

    wb.close()
    if not servidores:
        raise ErroProcessamento(f"'{caminho.name}': nenhum servidor válido encontrado.")
    return servidores, indice


# --------------------------------------------------------------------------
# 3. Faltas.xlsx  (blocos por servidor: horas por mês + dias calculados)
# --------------------------------------------------------------------------
def _mapear_colunas_cabecalho(ws, linha: int, arquivo: str) -> Tuple[int, int]:
    """Acha a 1ª coluna dos 12 meses de horas e dos 12 meses de resultado (dias)."""
    rotulos = {c: normalizar_texto(ws.cell(linha, c).value) for c in range(1, ws.max_column + 1)}
    cols_jan = [c for c, r in rotulos.items() if r == "JAN"]
    if len(cols_jan) < 2:
        raise ErroProcessamento(f"'{arquivo}', linha {linha}: cabeçalho de meses (horas e resultado) não encontrado.")
    c_horas, c_result = cols_jan[0], cols_jan[1]
    for desloc, mes in enumerate(MESES):
        if rotulos.get(c_horas + desloc) != mes or rotulos.get(c_result + desloc) != mes:
            raise ErroProcessamento(f"'{arquivo}', linha {linha}: sequência de meses fora do esperado (mês {mes}).")
    return c_horas, c_result


def _eh_ano(valor: Any) -> bool:
    return isinstance(valor, (int, float)) and not isinstance(valor, bool) and float(valor).is_integer() \
        and 1900 <= int(valor) <= 2200


def _dias_da_celula_resultado(ws_f, ws_v, linha: int, coluna: int, arquivo: str,
                              diario: Diario, nome: str) -> int:
    """
    Dias de falta de um mês, conforme a coluna 'Resultado' da planilha.
    O arquivo traz fórmulas sem valor em cache, então a fórmula é interpretada:
        =IF(X="",N,TRUNC(X/carga)+N)  ->  trunc(horas/carga) + N   (N = ajuste manual)
    """
    celula = ws_f.cell(linha, coluna)
    ref = f"{get_column_letter(coluna)}{linha}"
    valor = celula.value
    if valor is None or valor == "":
        return 0
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        return int(valor)
    if isinstance(valor, str) and valor.startswith("="):
        casado = RE_FORMULA_DIAS.match(valor)
        if casado:
            col_h, lin_h, se_vazio, col_c, lin_c, extra = casado.groups()
            horas = ws_f[f"{col_h}{lin_h}"].value
            if horas is None or horas == "":
                return 0 if se_vazio == '""' else int(float(se_vazio))
            carga = ws_f[f"{col_c}{lin_c}"].value
            if isinstance(carga, str):
                referencia = RE_REFERENCIA_CELULA.match(carga)
                if referencia:
                    carga = ws_f[f"{referencia.group(1)}{referencia.group(2)}"].value
            if not isinstance(horas, (int, float)) or not isinstance(carga, (int, float)) or carga <= 0:
                diario.aviso(arquivo, f"Célula {ref}: horas/carga horária inválidas ({horas!r}/{carga!r}); mês ignorado.",
                             linha, None, nome)
                return 0
            return math.trunc(horas / carga) + (int(float(extra)) if extra else 0)
        cache = ws_v.cell(linha, coluna).value
        if isinstance(cache, (int, float)):
            return int(cache)
        diario.aviso(arquivo, f"Célula {ref}: fórmula não interpretada ({valor}); mês ignorado.", linha, None, nome)
        return 0
    diario.aviso(arquivo, f"Célula {ref}: conteúdo inesperado {valor!r}; mês ignorado.", linha, None, nome)
    return 0


def ler_faltas(caminho: Path, diario: Diario) -> Dict[str, Grupo]:
    """
    Retorna {nome_normalizado: Grupo(itens=[{(ano, mes): dias_de_falta}, ...])}.
    Estrutura real: cada servidor é um bloco que começa numa linha com 'Carga horária'
    na coluna B; nas linhas seguintes, uma por ano, há horas (D:O) e dias (R:AC).
    """
    arquivo = caminho.name
    wb_f = abrir_planilha(caminho, data_only=False)
    wb_v = abrir_planilha(caminho, data_only=True)
    ws_f = _localizar_aba(
        wb_f,
        lambda w: any(_contem(w.cell(r, 2).value, "CARGA HORARIA") for r in range(1, min(w.max_row, 50) + 1)),
        arquivo, "linha com 'Carga horária' na coluna B")
    ws_v = wb_v[ws_f.title]

    grupos: Dict[str, Grupo] = {}
    bloco: Optional[Dict[str, Any]] = None

    for linha in range(1, ws_f.max_row + 1):
        if (_contem(ws_f.cell(linha, 2).value, "CARGA HORARIA")
                and _texto(ws_f.cell(linha, 1).value)):
            nome = _texto(ws_f.cell(linha, 1).value)
            matricula_bloco = normalizar_matricula(nome)
            # Em alguns arquivos, a coluna A do cabeçalho contém a matrícula
            # e o nome do servidor aparece na primeira linha de dados logo abaixo.
            if matricula_bloco is not None and linha < ws_f.max_row:
                nome_abaixo = _texto(ws_f.cell(linha + 1, 1).value)
                if nome_abaixo and normalizar_matricula(nome_abaixo) is None:
                    nome = nome_abaixo
            if not nome:
                diario.erro(arquivo, "Bloco sem nome do servidor (coluna A vazia).", linha)
                bloco = None
                continue
            c_horas, c_result = _mapear_colunas_cabecalho(ws_f, linha, arquivo)
            chave = f"MAT:{matricula_bloco}" if matricula_bloco is not None else normalizar_texto(nome)
            meses: Dict[Tuple[int, int], int] = {}
            if chave in grupos:
                diario.aviso(arquivo, "Mais de um bloco para o mesmo nome; todos serão somados.", linha, None, nome)
                grupos[chave].itens.append(meses)
            else:
                grupos[chave] = Grupo(nome, linha, [meses], matricula_bloco)
            bloco = {"nome": nome, "meses": meses, "c_horas": c_horas, "c_result": c_result,
                     "c_ano": 3, "matricula": matricula_bloco}
            continue

        conteudo = any(ws_f.cell(linha, c).value not in (None, "") for c in range(1, 4))
        if bloco is None:
            if conteudo:
                diario.aviso(arquivo, "Conteúdo fora de um bloco de servidor; linha ignorada.", linha)
            continue
        ano = ws_f.cell(linha, bloco["c_ano"]).value
        if not _eh_ano(ano):
            if conteudo:
                diario.aviso(arquivo, f"Linha sem ano reconhecível ({ano!r}); ignorada.", linha, None, bloco["nome"])
            continue
        ano = int(ano)
        for mes in range(1, 13):
            horas = ws_f.cell(linha, bloco["c_horas"] + mes - 1).value
            dias = _dias_da_celula_resultado(ws_f, ws_v, linha, bloco["c_result"] + mes - 1,
                                             arquivo, diario, bloco["nome"])
            if horas not in (None, "") and dias == 0 and ws_f.cell(linha, bloco["c_result"] + mes - 1).value in (None, ""):
                diario.aviso(arquivo, f"Horas lançadas em {mes:02d}/{ano} mas sem resultado calculado.",
                             linha, None, bloco["nome"])
            if dias:
                if (ano, mes) in bloco["meses"]:
                    diario.aviso(arquivo, f"Mês {mes:02d}/{ano} repetido no bloco; mantido o primeiro.",
                                 linha, None, bloco["nome"])
                else:
                    bloco["meses"][(ano, mes)] = dias
    wb_f.close()
    wb_v.close()
    return grupos


# --------------------------------------------------------------------------
# 4. Licencas.xlsx
# --------------------------------------------------------------------------
def ler_licencas(caminho: Path, diario: Diario) -> Dict[str, Grupo]:
    """Retorna grupos por matrícula quando disponível; caso contrário, por nome."""
    arquivo = caminho.name
    wb = abrir_planilha(caminho, data_only=True)
    ws = _localizar_aba(
        wb,
        lambda w: any(_contem(c.value, "SERVIDOR") for c in w[1]),
        arquivo,
        "cabeçalho 'Servidor' na primeira linha",
    )
    cabecalho = {normalizar_texto(c.value): c.column for c in ws[1] if c.value is not None}

    def achar(*trechos: str) -> int:
        for rotulo, col in cabecalho.items():
            if all(t in rotulo for t in trechos):
                return col
        raise ErroProcessamento(f"'{arquivo}': coluna '{' '.join(trechos)}' não encontrada. Cabeçalhos: {list(cabecalho)}")

    c_nome, c_tipo = achar("SERVIDOR"), achar("TIPO")
    c_ini, c_fim = achar("DATA", "INICIO"), achar("DATA", "FIM")
    c_matricula = next((col for rotulo, col in cabecalho.items() if "MAT" in rotulo), None)

    grupos: Dict[str, Grupo] = {}
    for linha in range(2, ws.max_row + 1):
        nome = _texto(ws.cell(linha, c_nome).value)
        tipo = _texto(ws.cell(linha, c_tipo).value)
        matricula = normalizar_matricula(ws.cell(linha, c_matricula).value) if c_matricula else None
        bruto_ini, bruto_fim = ws.cell(linha, c_ini).value, ws.cell(linha, c_fim).value
        if not nome and not tipo and bruto_ini is None and bruto_fim is None and matricula is None:
            continue
        faltando = [r for r, v in (("servidor", nome), ("tipo", tipo), ("data início", bruto_ini),
                                   ("data fim", bruto_fim)) if v in (None, "")]
        if faltando:
            diario.aviso(arquivo, f"Registro incompleto (falta: {', '.join(faltando)}). Ignorado.", linha, None, nome)
            continue
        try:
            inicio, fim = converter_data(bruto_ini), converter_data(bruto_fim)
        except ValueError as exc:
            diario.aviso(arquivo, f"{exc}. Registro ignorado.", linha, None, nome)
            continue
        if fim < inicio:
            diario.aviso(arquivo, f"Data fim ({fim:%d/%m/%Y}) anterior ao início ({inicio:%d/%m/%Y}). Registro ignorado.",
                         linha, None, nome)
            continue
        chave = f"MAT:{matricula}" if matricula is not None else normalizar_texto(nome)
        grupo = grupos.setdefault(chave, Grupo(nome, linha, matricula=matricula))
        grupo.itens.append(RegistroLicenca(linha, nome, tipo, inicio, fim))
    wb.close()
    return grupos


# --------------------------------------------------------------------------
# 5. Associação por matrícula
# --------------------------------------------------------------------------
def _tokens_prefixo(a: List[str], b: List[str]) -> bool:
    n = min(len(a), len(b))
    return n >= 3 and a[:n] == b[:n]


def resolver_matricula(chave: str, grupo: Grupo, arquivo: str,
                       indice: Dict[str, Dict[str, Any]], diario: Diario) -> Optional[int]:
    """Nome -> matrícula. Exato; senão prefixo único (avisado); homônimo/sem par: não atribui."""
    if chave in ALIAS_NOMES:
        return ALIAS_NOMES[chave]
    n = len(grupo.itens)
    if chave in indice:
        mats = sorted(indice[chave]["matriculas"])
        if len(mats) == 1:
            return mats[0]
        diario.aviso(arquivo, f"Nome pertence a mais de uma matrícula ({', '.join(map(str, mats))}); "
                              f"{n} ocorrência(s) NÃO atribuída(s). Use ALIAS_NOMES para resolver.",
                     grupo.linha, None, grupo.nome)
        return None
    tokens = chave.split()
    candidatos = [c for c in indice if _tokens_prefixo(tokens, c.split())]
    if len(candidatos) == 1 and len(indice[candidatos[0]]["matriculas"]) == 1:
        mat = next(iter(indice[candidatos[0]]["matriculas"]))
        diario.aviso(arquivo, f"Correspondência APROXIMADA com '{indice[candidatos[0]]['nome']}' (matrícula {mat}); confirme.",
                     grupo.linha, mat, grupo.nome)
        return mat
    motivo = "mais de um servidor compatível" if candidatos else "sem correspondente em Servidores.xlsx"
    diario.aviso(arquivo, f"Nome não associado ({motivo}); {n} ocorrência(s) NÃO atribuída(s). "
                          f"Corrija o nome ou use ALIAS_NOMES.", grupo.linha, None, grupo.nome)
    return None


def organizar_por_matricula(grupos: Dict[str, Grupo], arquivo: str,
                            indice: Dict[str, Dict[str, Any]], diario: Diario) -> Dict[int, List[Any]]:
    """{matrícula: [itens]} — evita varrer as planilhas a cada servidor."""
    por_matricula: Dict[int, List[Any]] = {}
    nomes_usados: Dict[int, str] = {}
    for chave, grupo in grupos.items():
        mat = grupo.matricula
        if mat is None:
            mat = resolver_matricula(chave, grupo, arquivo, indice, diario)
        if mat is None:
            continue
        if mat in nomes_usados:
            diario.aviso(arquivo, f"Matrícula {mat} recebeu dados de dois nomes ({nomes_usados[mat]!r} e {grupo.nome!r}).",
                         grupo.linha, mat, grupo.nome)
        nomes_usados[mat] = grupo.nome
        por_matricula.setdefault(mat, []).extend(grupo.itens)
    return por_matricula


# --------------------------------------------------------------------------
# 6. Cálculos
# --------------------------------------------------------------------------
def calcular_dias_no_periodo(ini: date, fim: date, p_ini: date, p_fim: date) -> int:
    """Dias (inclusivos) da interseção entre [ini, fim] e o período [p_ini, p_fim]."""
    inicio, termino = max(ini, p_ini), min(fim, p_fim)
    return (termino - inicio).days + 1 if inicio <= termino else 0


def _uniao_em_dias(intervalos: List[Tuple[date, date]]) -> int:
    """Total de dias da união dos intervalos (dia sobreposto conta uma só vez)."""
    total, atual_ini, atual_fim = 0, None, None
    for ini, fim in sorted(intervalos):
        if atual_fim is None or ini > atual_fim:
            if atual_fim is not None:
                total += (atual_fim - atual_ini).days + 1
            atual_ini, atual_fim = ini, fim
        elif fim > atual_fim:
            atual_fim = fim
    if atual_fim is not None:
        total += (atual_fim - atual_ini).days + 1
    return total


def calcular_afastamentos(servidor: Servidor, registros: List[RegistroLicenca], diario: Diario,
                          nao_classificados: Dict[str, List[int]],
                          categorias_ignoradas: Optional[Set[str]] = None) -> Dict[str, int]:
    """Dias de afastamento por categoria dentro do período aquisitivo."""
    intervalos: Dict[str, List[Tuple[date, date]]] = {
        CAT_ACOMPANHAMENTO: [], CAT_LSR: [], CAT_CARGO_DESATIVADO: [], CAT_AUXILIO_DOENCA: []}
    soma_bruta = {c: 0 for c in intervalos}

    for reg in registros:
        dias = calcular_dias_no_periodo(reg.inicio, reg.fim, servidor.inicio, servidor.fim)
        if dias == 0:
            continue
        categoria = TIPOS_LICENCA.get(normalizar_tipo(reg.tipo))
        if categoria is None:
            acumulado = nao_classificados.setdefault(reg.tipo, [0, 0])
            acumulado[0] += 1
            acumulado[1] += dias
            continue
        if categorias_ignoradas and categoria in categorias_ignoradas:
            continue
        intervalos[categoria].append((max(reg.inicio, servidor.inicio), min(reg.fim, servidor.fim)))
        soma_bruta[categoria] += dias

    resultado: Dict[str, int] = {}
    for categoria, lista in intervalos.items():
        resultado[categoria] = _uniao_em_dias(lista)
        if soma_bruta[categoria] != resultado[categoria]:
            diario.aviso(ARQ_LICENCAS, f"Registros sobrepostos na categoria '{categoria}': soma bruta "
                         f"{soma_bruta[categoria]} dia(s); contados {resultado[categoria]} (sem duplicar dias).",
                         None, servidor.matricula, servidor.nome)
    return resultado


def calcular_dias_acompanhamento(servidor: Servidor, registros: List[RegistroLicenca],
                                 diario: Diario) -> int:
    """Conta acompanhamento no período original, antes de estendê-lo."""
    intervalos: List[Tuple[date, date]] = []
    soma_bruta = 0
    for reg in registros:
        if TIPOS_LICENCA.get(normalizar_tipo(reg.tipo)) != CAT_ACOMPANHAMENTO:
            continue
        dias = calcular_dias_no_periodo(reg.inicio, reg.fim, servidor.inicio, servidor.fim)
        if dias:
            intervalos.append((max(reg.inicio, servidor.inicio), min(reg.fim, servidor.fim)))
            soma_bruta += dias
    dias_acompanhamento = _uniao_em_dias(intervalos)
    if soma_bruta != dias_acompanhamento:
        diario.aviso(ARQ_LICENCAS, f"Registros sobrepostos na categoria '{CAT_ACOMPANHAMENTO}': soma bruta "
                     f"{soma_bruta} dia(s); contados {dias_acompanhamento} (sem duplicar dias).",
                     None, servidor.matricula, servidor.nome)
    return dias_acompanhamento


def calcular_dias_categoria(servidor: Servidor, registros: List[RegistroLicenca], categoria: str,
                            diario: Diario) -> int:
    """Conta os dias únicos de uma categoria dentro do período aquisitivo atual."""
    intervalos: List[Tuple[date, date]] = []
    soma_bruta = 0
    for reg in registros:
        if TIPOS_LICENCA.get(normalizar_tipo(reg.tipo)) != categoria:
            continue
        dias = calcular_dias_no_periodo(reg.inicio, reg.fim, servidor.inicio, servidor.fim)
        if dias:
            intervalos.append((max(reg.inicio, servidor.inicio), min(reg.fim, servidor.fim)))
            soma_bruta += dias
    total = _uniao_em_dias(intervalos)
    if soma_bruta != total:
        diario.aviso(ARQ_LICENCAS, f"Registros sobrepostos na categoria '{categoria}': soma bruta "
                     f"{soma_bruta} dia(s); contados {total} (sem duplicar dias).",
                     None, servidor.matricula, servidor.nome)
    return total


def estender_periodo_por_afastamentos(servidor: Servidor, registros: List[RegistroLicenca]) -> None:
    """Estende o período pelos dias integrais de ACF/LSR que o alcançam.

    A data inicial fica fixa. Cada afastamento que começa até o fim vigente
    suspende o período por sua duração inclusiva; a nova data final pode alcançar
    outros afastamentos, então a busca é repetida até estabilizar.
    """
    categorias = {CAT_ACOMPANHAMENTO, CAT_LSR}
    intervalos = sorted(
        (reg.inicio, reg.fim)
        for reg in registros
        if TIPOS_LICENCA.get(normalizar_tipo(reg.tipo)) in categorias and reg.fim >= servidor.inicio
    )
    processados: Set[Tuple[date, date]] = set()
    suspensoes: List[Tuple[date, date]] = []
    while True:
        alcancados = [i for i in intervalos
                      if i not in processados and i[0] <= servidor.fim]
        if not alcancados:
            break
        total_anterior = _uniao_em_dias(suspensoes)
        suspensoes.extend(alcancados)
        dias = _uniao_em_dias(suspensoes) - total_anterior
        processados.update(alcancados)
        servidor.fim += timedelta(days=dias)


def avaliar_mes(ano: int, mes: int, p_ini: date, p_fim: date) -> Tuple[bool, int, int]:
    """
    Faltas só existem agregadas por mês. Regra: o mês pertence ao período que contém a
    maior parte de seus dias (empate -> período que começa nesse mês).
    Retorna (conta?, dias_do_mês_dentro_do_período, dias_do_mês).
    """
    dim = calendar.monthrange(ano, mes)[1]
    m_ini, m_fim = date(ano, mes, 1), date(ano, mes, dim)
    dentro = calcular_dias_no_periodo(m_ini, m_fim, p_ini, p_fim)
    if dentro == 0:
        return False, 0, dim
    if dentro == dim:
        return True, dim, dim
    conta = dentro * 2 > dim or (dentro * 2 == dim and m_ini <= p_ini <= m_fim)
    return conta, dentro, dim


def contar_faltas(servidor: Servidor, blocos: List[Dict[Tuple[int, int], int]], diario: Diario) -> int:
    total = 0
    for bloco in blocos:
        for (ano, mes), dias in bloco.items():
            conta, dentro, dim = avaliar_mes(ano, mes, servidor.inicio, servidor.fim)
            if dentro == 0:
                continue
            if conta:
                total += dias
            if dentro < dim:
                diario.info(ARQ_FALTAS, f"Mês de fronteira {mes:02d}/{ano}: {dentro}/{dim} dia(s) dentro do período; "
                            f"{dias} falta(s) {'CONTABILIZADA(S)' if conta else 'não contabilizada(s)'}.",
                            None, servidor.matricula, servidor.nome)
    return total


def apurar(servidores: List[Servidor], faltas: Dict[int, List[Any]], licencas: Dict[int, List[Any]],
           diario: Diario) -> List[Tuple[Any, ...]]:
    """Uma linha por servidor/período, com LSR e cargo desativado separados."""
    nao_classificados: Dict[str, List[int]] = {}
    linhas = []
    hoje = date.today()
    ultimo_dia_mes = date(hoje.year, hoje.month, calendar.monthrange(hoje.year, hoje.month)[1])

    # Uma suspensão que estende um período também desloca os períodos seguintes
    # do mesmo servidor, mantendo a duração original de cada um.
    por_matricula: Dict[int, List[Servidor]] = {}
    for servidor in servidores:
        por_matricula.setdefault(servidor.matricula, []).append(servidor)
    for matricula, periodos in por_matricula.items():
        deslocamento = 0
        for periodo in sorted(periodos, key=lambda s: (s.inicio, s.fim, s.linha)):
            duracao = periodo.fim - periodo.inicio
            periodo.inicio += timedelta(days=deslocamento)
            periodo.fim = periodo.inicio + duracao
            fim_original_deslocado = periodo.fim
            estender_periodo_por_afastamentos(periodo, licencas.get(matricula, []))
            deslocamento += (periodo.fim - fim_original_deslocado).days

    for s in servidores:
        registros = licencas.get(s.matricula, [])
        dias_lsr = calcular_dias_categoria(s, registros, CAT_LSR, diario)
        dias_acompanhamento = calcular_dias_acompanhamento(s, registros, diario)
        afast = calcular_afastamentos(s, registros, diario, nao_classificados,
                                      categorias_ignoradas={CAT_ACOMPANHAMENTO, CAT_LSR})
        avisos_observacao = []
        if s.fim > ultimo_dia_mes:
            avisos_observacao.append("Incompleto")
        if any(registro.fim > ultimo_dia_mes for registro in registros):
            avisos_observacao.append("Servidor de licença")
        observacoes = "; ".join(avisos_observacao) or None
        linhas.append((s.matricula, s.nome, s.periodo_texto,
                       contar_faltas(s, faltas.get(s.matricula, []), diario),
                       dias_acompanhamento, dias_lsr, afast[CAT_CARGO_DESATIVADO],
                       afast[CAT_AUXILIO_DOENCA], observacoes))
    for tipo, (qtd, dias) in sorted(nao_classificados.items()):
        diario.info(ARQ_LICENCAS, f"Tipo sem categoria no relatório: '{tipo}' — {qtd} registro(s), "
                    f"{dias} dia(s) dentro de períodos aquisitivos (NÃO somados). Confirme se deve ser classificado.")
    return linhas


# --------------------------------------------------------------------------
# 7/8. Relatorio.xlsx
# --------------------------------------------------------------------------
def gerar_relatorio(pasta: Path, linhas: List[Tuple[Any, ...]], diario: Diario) -> Path:
    modelo = Path(__file__).resolve().parent.parent / "data" / ARQ_RELATORIO
    if not modelo.is_file():
        raise ErroProcessamento(f"Não foi encontrado o modelo do relatório: '{modelo}'.")
    wb = load_workbook(modelo)
    ws = wb["Plan1"]

    # O modelo mantém os próprios títulos e estilos. Limpa somente conteúdo antigo.
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.value = None
    for num_linha, linha in enumerate(linhas, start=2):
        # Repete nas linhas de dados a altura padrão definida pelo próprio modelo.
        ws.row_dimensions[num_linha].height = ws.sheet_format.defaultRowHeight
        valores = list(linha)
        # Zeros em faltas e dias afastados ficam em branco no relatório.
        for coluna in (3, 4, 5, 6, 7):
            if valores[coluna] == 0:
                valores[coluna] = None
        for coluna, valor in enumerate(valores, start=1):
            cell = ws.cell(num_linha, coluna)
            cell.value = valor
            if coluna in (1, 3, 4, 5, 6, 7, 8, 9):
                alinhamento = copy(cell.alignment)
                alinhamento.horizontal = "center"
                alinhamento.vertical = "center"
                cell.alignment = alinhamento

    vermelho_claro = PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid")
    vermelho_medio = PatternFill(start_color="E06666", end_color="E06666", fill_type="solid")
    vermelho_escuro = PatternFill(start_color="CC0000", end_color="CC0000", fill_type="solid")
    faixa_faltas = f"D2:D{max(ws.max_row, 2)}"
    ws.conditional_formatting.add(
        faixa_faltas,
        CellIsRule(operator="greaterThan", formula=["23"], fill=vermelho_escuro,
                   font=Font(color="FFFFFF"), stopIfTrue=True))
    ws.conditional_formatting.add(
        faixa_faltas,
        CellIsRule(operator="greaterThan", formula=["14"], fill=vermelho_medio, stopIfTrue=True))
    ws.conditional_formatting.add(
        faixa_faltas,
        CellIsRule(operator="greaterThan", formula=["5"], fill=vermelho_claro, stopIfTrue=True))

    verde = PatternFill(start_color="A9D08E", end_color="A9D08E", fill_type="solid")
    ws.conditional_formatting.add(
        f"H2:H{max(ws.max_row, 2)}",
        CellIsRule(operator="greaterThanOrEqual", formula=[str(LIMITE_AUXILIO_DOENCA)], fill=verde))

    destino = pasta / ARQ_RELATORIO
    try:
        wb.save(destino)
    except PermissionError:
        raise ErroProcessamento(f"Não foi possível gravar '{destino}'. Feche o arquivo se estiver aberto no Excel.")
    except OSError as exc:
        raise ErroProcessamento(f"Erro ao gravar '{destino}': {exc}")
    return destino


# --------------------------------------------------------------------------
# Execução
# --------------------------------------------------------------------------
def imprimir_resumo(destino: Path, total: int, diario: Diario) -> None:
    print(f"\nRelatório gerado: {destino}")
    print(f"Linhas no relatório: {total}")
    print(f"Inconsistências: {diario.contar('ERRO')} erro(s), {diario.contar('AVISO')} aviso(s), "
          f"{diario.contar('INFO')} informação(ões).")
    for item in diario.itens:
        if item.nivel in ("ERRO", "AVISO"):
            onde = f"{item.arquivo}" + (f" linha {item.linha}" if item.linha else "")
            quem = f" [mat. {item.matricula}]" if item.matricula else ""
            print(f"  {item.nivel}: {onde}{quem} {item.nome}: {item.mensagem}")


def main(argv: Optional[List[str]] = None) -> int:
    try:  # console do Windows
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    parser = argparse.ArgumentParser(
        prog="main.py", description="Gera Relatorio.xlsx com faltas e afastamentos por período aquisitivo.")
    parser.add_argument("folder", nargs="?", help="Pasta com Servidores.xlsx (Faltas.xlsx e Licencas.xlsx são opcionais) "
                                                  "(o Relatorio.xlsx será gravado nela).")
    args = parser.parse_args(argv)

    try:
        pasta, caminhos = validar_entrada(args.folder)
        diario = Diario()
        servidores, indice = ler_servidores(caminhos[ARQ_SERVIDORES], diario)
        faltas = (
            organizar_por_matricula(ler_faltas(caminhos[ARQ_FALTAS], diario), ARQ_FALTAS, indice, diario)
            if caminhos[ARQ_FALTAS].is_file() else {}
        )
        licencas = (
            organizar_por_matricula(ler_licencas(caminhos[ARQ_LICENCAS], diario), ARQ_LICENCAS, indice, diario)
            if caminhos[ARQ_LICENCAS].is_file() else {}
        )
        linhas = apurar(servidores, faltas, licencas, diario)
        destino = gerar_relatorio(pasta, linhas, diario)
        imprimir_resumo(destino, len(linhas), diario)
    except ErroProcessamento as exc:
        print(f"ERRO: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
