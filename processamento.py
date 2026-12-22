# -*- coding: utf-8 -*-
"""
processamento.py
================
Monta o mailing estratégico do dia: parte da remessa diária da carteira e
cruza com nove bases auxiliares (telefones, financeiro, pré-judicial,
promessas, sem ação, cancelados/quebrados, colchão de acordos, colchão
vencido e agendamentos), gerando uma base única em Excel.

Tradução para Python de um conjunto de macros VBA. Não depende de
interface: a tela fica em main.py, e este módulo também roda sozinho:

    python processamento.py              # processa e salva o resultado
    python processamento.py --verificar  # só confere os arquivos de entrada
"""

import argparse
import csv
import glob
import os
import sys
import time
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from typing import Callable, Optional

from openpyxl import load_workbook, Workbook


# ─────────────────────────────────────────────────────────────────────────────
# Configuração (variáveis de ambiente ou .env)
# ─────────────────────────────────────────────────────────────────────────────
if getattr(sys, "frozen", False):          # executável do PyInstaller
    PASTA_BASE = os.path.dirname(sys.executable)
else:
    PASTA_BASE = os.path.dirname(os.path.abspath(__file__))

try:
    from dotenv import load_dotenv
    load_dotenv(os.path.join(PASTA_BASE, ".env"))
    load_dotenv()
except ImportError:
    pass


def _pasta_env(variavel: str, padrao: str) -> str:
    return os.path.expanduser(os.getenv(variavel, padrao))


PASTA_CONTROLE = _pasta_env("MAILING_PASTA_CONTROLE", os.path.join(PASTA_BASE, "exemplos", "controle"))
PASTA_REMESSA = _pasta_env("MAILING_PASTA_REMESSA", os.path.join(PASTA_BASE, "exemplos", "remessas"))
PASTA_FINANCEIRO = _pasta_env("MAILING_PASTA_FINANCEIRO", os.path.join(PASTA_BASE, "exemplos", "financeiro"))
DIAS_BUSCA = int(os.getenv("MAILING_DIAS_BUSCA", "10"))

# Código de cada cooperativa, usado para montar a chave do contrato
COOP_CODIGOS = {
    "COOPERATIVA ALFA":  "0001",
    "COOPERATIVA BETA":  "0002",
    "COOPERATIVA GAMA":  "0003",
    "COOPERATIVA DELTA": "0004",
}

MESES_PTBR = {
    1: "Janeiro",  2: "Fevereiro", 3: "Março",     4: "Abril",
    5: "Maio",     6: "Junho",     7: "Julho",     8: "Agosto",
    9: "Setembro", 10: "Outubro",  11: "Novembro", 12: "Dezembro",
}


# ─────────────────────────────────────────────────────────────────────────────
# Arquivos de entrada
# ─────────────────────────────────────────────────────────────────────────────
@dataclass(frozen=True)
class Entrada:
    rotulo: str
    raiz: str        # "controle", "remessa" ou "financeiro"
    subpasta: str
    modelo: str      # nome do arquivo; {dd} {mm} {yy} {yyyy} viram a data
    descricao: str


ENTRADAS = {
    "telefones": Entrada(
        "Telefones", "controle", "telefones", "BASE_TELEFONES_{dd}.{mm}.{yyyy}_CSV.csv",
        "Extraída do sistema de cobrança: telefones classificados por probabilidade de "
        "contato (HOT, ALTA e MÉDIA) e o código do cadastro, para cruzar com os contratos."),
    "remessa": Entrada(
        "Remessa", "remessa", "Remessa", "*.csv (mais recente)",
        "Arquivo principal. A remessa diária do cliente, gerada em D-2: uma linha por "
        "contrato, com conta, cooperativa, flags (VIP, judicial, prejuízo) e dias de atraso."),
    "financeiro": Entrada(
        "Financeiro", "financeiro", "", "Financeiro_{dd}_{mm}.xlsx",
        "Financeiro mensal do portal do cliente: garantia, modalidade, total da dívida, "
        "classificação e número do caso."),
    "prejudi": Entrada(
        "Pré-Judi", "controle", "prejudi", "PreJudi_{dd}_{mm}_{yyyy}.xlsx",
        "Base do pré-judicial: fase de cobrança e número do processo, ligada pelo número do caso."),
    "promessas": Entrada(
        "Promessas", "controle", "promessas", "Promessas_{dd}_{mm}.xlsx",
        "Promessas de pagamento em aberto."),
    "sem_acao": Entrada(
        "Sem Ação", "controle", "sem_acao", "SemAcao_{dd}_{mm}_{yyyy}.xlsx",
        "Cadastros que estão sem acionamento no sistema de cobrança."),
    "cancelados": Entrada(
        "Cancelados/Quebrados", "controle", "cancelados_quebrados",
        "Cancelados&Quebrados_{dd}_{mm}_{yyyy}.xlsx",
        "Contratos com acordo cancelado ou quebrado."),
    "colchao": Entrada(
        "Colchão", "controle", "colchao", "Colchão_{dd}_{mm}.xlsx",
        "Contratos com acordo ativo (colchão de acordos)."),
    "vencidos_colchao": Entrada(
        "Vencidos Colchão", "controle", "vencidos_colchao", "Vencidos_Colchao_{dd}_{mm}.xlsx",
        "Acordos do colchão com parcela vencida; a partir dela são calculados os dias de atraso."),
    "agendamentos": Entrada(
        "Agendamentos", "controle", "agendamentos",
        "LISTA_PENDÊNCIA_AGENDAMENTOS_{dd}_{mm}_{yy}.csv",
        "Agendamentos ativos do sistema de cobrança: data da pendência e operadores de "
        "origem (DE) e destino (PARA)."),
}

# Etapas do processamento, na ordem. A interface percorre esta lista.
ETAPAS = [
    ("1. Importando telefones (CSV)",         ("_importar_telefones",)),
    ("2. Importando remessa principal (CSV)", ("_importar_remessa",)),
    ("3. Cruzando telefones com a base",      ("_cruzar_telefones", "_criar_melhores_numeros")),
    ("4. Cruzando financeiro",                ("_cruzar_financeiro",)),
    ("5. Cruzando Pré-Judi",                  ("_cruzar_prejudi",)),
    ("6. Verificando promessas",              ("_verificar_promessas",)),
    ("7. Verificando sem ação",               ("_verificar_sem_acao",)),
    ("8. Cruzando cancelados/quebrados",      ("_cruzar_cancelados",)),
    ("9. Cruzando colchão",                   ("_cruzar_colchao",)),
    ("10. Cruzando vencidos colchão",         ("_cruzar_vencidos_colchao",)),
    ("11. Verificando agendamentos",          ("_verificar_agendamentos",)),
]


# ─────────────────────────────────────────────────────────────────────────────
# Helpers gerais
# ─────────────────────────────────────────────────────────────────────────────
def limpar_valor_csv(valor) -> str:
    s = str(valor).strip()
    if s.startswith('="') and s.endswith('"'):
        s = s[2:-1]
    s = s.replace('"', '').replace("'", '').strip()
    return s


def gerar_formula_contrato(cooperativa, nr_contrato) -> str:
    """Chave do contrato: código da cooperativa (4) + conta com zeros à esquerda (8)."""
    coop = limpar_valor_csv(cooperativa).upper()
    codigo = COOP_CODIGOS.get(coop, "")
    if not codigo:
        return ""
    nr = limpar_valor_csv(nr_contrato)
    if not nr:
        return ""
    try:
        conta_num = str(int(float(nr))).zfill(8)
        return codigo + conta_num
    except ValueError:
        return codigo + nr.zfill(8)


def limpa_numero(valor) -> str:
    s = str(valor)
    return "".join(c for c in s if c.isdigit())


def normaliza_contrato(valor) -> str:
    txt = str(valor).strip().replace("'", "").replace(" ", "")
    txt = txt.lstrip("0") or "0"
    return txt


def numero_valido(valor) -> bool:
    return len(limpa_numero(valor)) >= 9


def tipo_telefone(numero) -> str:
    n = limpa_numero(numero)
    if not n:
        return ""
    if len(n) == 11 and n[2] == "9":
        return "Celular"
    if len(n) == 10:
        return "Fixo"
    return "Invalido"


def faixa_atraso(dias) -> str:
    try:
        d = int(dias)
    except (ValueError, TypeError):
        return ""
    if d <= 180:  return "0 a 180"
    if d <= 360:  return "181 a 360"
    if d <= 540:  return "361 a 540"
    if d <= 720:  return "541 a 720"
    if d <= 1080: return "721 a 1080"
    if d <= 1800: return "1081 a 1800"
    return "Acima de 1800"


def caminho_mes(raiz: str, d: date = None) -> str:
    """Retorna raiz/ano/MêsPTBR SEM criar pastas (leitura de arquivos de entrada)."""
    if d is None:
        d = date.today()
    return os.path.join(raiz, str(d.year), MESES_PTBR[d.month])


def pasta_mes_saida(raiz: str, d: date = None) -> str:
    """Retorna raiz/ano/MêsPTBR e CRIA as pastas (usado apenas para o resultado)."""
    caminho = caminho_mes(raiz, d)
    os.makedirs(caminho, exist_ok=True)
    return caminho


def aplicar_data(modelo: str, d: date) -> str:
    """Troca {dd}, {mm}, {yy} e {yyyy} no nome do arquivo pela data informada."""
    return (modelo
            .replace("{dd}",   d.strftime("%d"))
            .replace("{mm}",   d.strftime("%m"))
            .replace("{yy}",   d.strftime("%y"))
            .replace("{yyyy}", d.strftime("%Y")))


def buscar_arquivo_recente(raiz: str, template: str,
                           dias_atras: int = None,
                           extensoes_extra: list = None) -> Optional[str]:
    """
    Procura raiz/{ano}/{MêsPTBR}/{template} com a data de hoje e vai voltando
    um dia por vez até `dias_atras` dias. Não cria pastas.
    """
    if dias_atras is None:
        dias_atras = DIAS_BUSCA
    hoje = date.today()
    for delta in range(dias_atras + 1):
        d = hoje - timedelta(days=delta)
        nome = aplicar_data(template, d)

        pasta = caminho_mes(raiz, d)
        candidatos = [os.path.join(pasta, nome)]

        if extensoes_extra:
            base_sem_ext = os.path.splitext(nome)[0]
            for ext in extensoes_extra:
                candidatos.append(os.path.join(pasta, base_sem_ext + ext))

        for c in candidatos:
            if os.path.isfile(c):
                return c

    return None


def pasta_raiz(nome: str) -> str:
    return {"controle": PASTA_CONTROLE, "remessa": PASTA_REMESSA,
            "financeiro": PASTA_FINANCEIRO}[nome]


def pasta_remessa(d: date = None) -> str:
    return os.path.join(caminho_mes(PASTA_REMESSA, d), "Remessa")


def localizar_entrada(chave: str) -> Optional[str]:
    """Caminho do arquivo de entrada mais recente (ou None)."""
    if chave == "remessa":
        csvs = sorted(glob.glob(os.path.join(pasta_remessa(), "*.csv")),
                      key=os.path.getmtime, reverse=True)
        return csvs[0] if csvs else None

    entrada = ENTRADAS[chave]
    raiz = pasta_raiz(entrada.raiz)
    if entrada.subpasta:
        raiz = os.path.join(raiz, entrada.subpasta)
    return buscar_arquivo_recente(raiz, entrada.modelo)


def verificar_arquivos_entrada() -> list:
    """Para cada entrada: (rótulo, encontrado, detalhe). Usado pela tela 'Verificar'."""
    hoje = date.today()
    resultados = []
    for chave, entrada in ENTRADAS.items():
        caminho = localizar_entrada(chave)
        if caminho and os.path.isfile(caminho):
            nome = os.path.basename(caminho)
            mtime = date.fromtimestamp(os.path.getmtime(caminho))
            detalhe = nome if mtime == hoje else f"{nome}  (ref: {mtime.strftime('%d/%m/%Y')})"
            resultados.append((entrada.rotulo, True, detalhe))
        else:
            resultados.append((entrada.rotulo, False, "Não encontrado"))
    return resultados


def diagnosticar_arquivos(log_callback=None):
    """
    Reporta quais arquivos de entrada foram encontrados e, para os que faltam,
    onde e com que nome eles estavam sendo procurados hoje.
    """
    log = log_callback or (lambda m, t="info": print(f"[{t}] {m}"))
    hoje = date.today()

    log(f"Data de referência: {hoje.strftime('%d/%m/%Y')} — arquivos mais recentes "
        f"aceitos (até {DIAS_BUSCA} dias) se não houver do dia", "section")
    log("", "muted")

    encontrados = 0
    for chave, entrada in ENTRADAS.items():
        caminho = localizar_entrada(chave)
        if caminho:
            log(f"✔ {entrada.rotulo:<25} {os.path.basename(caminho)}", "ok")
            encontrados += 1
            continue

        log(f"✘ {entrada.rotulo:<25} Não encontrado", "err")
        if chave == "remessa":
            log(f"  Procurado em: {pasta_remessa(hoje)}", "warn")
        else:
            raiz = pasta_raiz(entrada.raiz)
            if entrada.subpasta:
                raiz = os.path.join(raiz, entrada.subpasta)
            log(f"  Procurado em: {caminho_mes(raiz, hoje)}", "warn")
            log(f"  Nome esperado hoje: {aplicar_data(entrada.modelo, hoje)}", "warn")

    log("", "muted")
    log(f"{encontrados}/{len(ENTRADAS)} arquivos encontrados", "section")
    return encontrados


def ler_xlsx(caminho: str, sheet_index: int = 0):
    """Lê .xlsx ou .xls e devolve (headers, rows-como-dicts)."""
    ext = os.path.splitext(caminho)[1].lower()
    if ext == ".xls":
        try:
            import xlrd
            wb = xlrd.open_workbook(caminho)
            ws = wb.sheets()[sheet_index]
            all_rows = [ws.row_values(i) for i in range(ws.nrows)]
        except ImportError:
            raise ImportError(
                "Instale 'xlrd' para ler arquivos .xls:  pip install xlrd"
            )
    else:
        wb = load_workbook(caminho, read_only=True, data_only=True)
        ws = wb.worksheets[sheet_index]
        all_rows = list(ws.iter_rows(values_only=True))
        wb.close()

    if not all_rows:
        return [], []
    headers = [str(h).strip() if h is not None else "" for h in all_rows[0]]
    data = [dict(zip(headers, row)) for row in all_rows[1:]]
    return headers, data


def col_index(headers: list, nome: str) -> int:
    nome_lower = nome.lower()
    for i, h in enumerate(headers):
        if h.lower() == nome_lower:
            return i
    raise KeyError(f"Coluna não encontrada: {nome}")


def ler_csv(caminho: str) -> list:
    """CSV separado por ';' (UTF-8 com ou sem BOM), já com os valores limpos."""
    rows = []
    with open(caminho, encoding="utf-8-sig", errors="replace") as f:
        reader = csv.DictReader(f, delimiter=";")
        for row in reader:
            rows.append({k: limpar_valor_csv(v) if isinstance(v, str) else v
                         for k, v in row.items()})
    return rows


# ─────────────────────────────────────────────────────────────────────────────
# Processador principal
# ─────────────────────────────────────────────────────────────────────────────
class ProcessadorRemessa:
    # Possíveis nomes da coluna de nome do devedor na remessa (fallback).
    # Ajuste/adicione aqui se o cabeçalho da remessa mudar.
    COLUNAS_NOME_REMESSA = [
        "Nome",
        "Nome Devedor",
        "NOME",
        "NOME DEVEDOR",
        "Nome do Devedor",
        "Nome Cliente",
        "Cliente",
    ]

    def __init__(self, log_callback: Callable[[str, str], None] = None):
        self.log = log_callback or (lambda m, t="info": print(f"[{t}] {m}"))
        self.base: list[dict] = []
        self.arquivos_usados: list[str] = []
        self.tel_headers: list = []
        self.tel_rows: list = []

    # ── Orquestrador ────────────────────────────────────────────────────────
    def executar_etapa(self, titulo: str, metodos: tuple):
        self._section(titulo)
        for metodo in metodos:
            getattr(self, metodo)()

    def executar_tudo(self, caminho_saida: str = None) -> str:
        t0 = time.time()
        for titulo, metodos in ETAPAS:
            self.executar_etapa(titulo, metodos)

        self._section("12. Exportando resultado")
        caminho_saida = self._exportar_resultado(caminho_saida)

        self._section("Resumo final")
        elapsed = time.time() - t0
        m, s = divmod(int(elapsed), 60)
        self.log(f"Tempo total: {m}m {s}s", "ok")
        self.log(f"Registros na base: {len(self.base)}", "ok")
        self.log(f"Arquivo de saída: {caminho_saida}", "ok")
        self.log("", "muted")
        self.log("Arquivos utilizados:", "section")
        for arq in self.arquivos_usados:
            self.log(f"  • {arq}", "info")
        return caminho_saida

    # ── Seções ──────────────────────────────────────────────────────────────
    def _section(self, titulo: str):
        self.log("", "muted")
        self.log(f"{'─'*50}", "muted")
        self.log(titulo, "section")

    def _abrir_entrada(self, chave: str, nivel_ausente: str = "warn") -> Optional[str]:
        """Localiza o arquivo da entrada, registra no log e devolve o caminho."""
        caminho = localizar_entrada(chave)
        rotulo = ENTRADAS[chave].rotulo
        if not caminho:
            self.log(f"Arquivo {rotulo} não encontrado.", nivel_ausente)
            return None
        self.log(f"Arquivo: {os.path.basename(caminho)}", "ok")
        self.arquivos_usados.append(os.path.basename(caminho))
        return caminho

    # ── 1. Telefones CSV ─────────────────────────────────────────────────────
    def _importar_telefones(self):
        caminho = self._abrir_entrada("telefones", "err")
        if not caminho:
            self.tel_headers = []
            self.tel_rows = []
            return

        rows = ler_csv(caminho)
        self.tel_headers = list(rows[0].keys()) if rows else []
        self.tel_rows = rows
        self.log(f"{len(rows)} registros de telefone carregados.", "info")

    # ── 2. Remessa CSV ───────────────────────────────────────────────────────
    # Usa o CSV mais recente de PASTA_REMESSA/{ano}/{MêsPTBR}/Remessa/
    def _importar_remessa(self):
        caminho = self._abrir_entrada("remessa", "err")
        if not caminho:
            self.base = []
            return

        rows = ler_csv(caminho)
        self.log(f"{len(rows)} registros na remessa.", "info")

        # Descobre qual coluna da remessa contém o nome do devedor (fallback)
        col_nome_remessa = ""
        if rows:
            cabecalho = {str(k).strip().lower(): k for k in rows[0].keys()}
            for candidata in self.COLUNAS_NOME_REMESSA:
                achou = cabecalho.get(candidata.strip().lower())
                if achou:
                    col_nome_remessa = achou
                    break
        if col_nome_remessa:
            self.log(f"Coluna de nome na remessa: '{col_nome_remessa}' (usada como fallback).", "info")
        else:
            self.log("Nenhuma coluna de nome encontrada na remessa — fallback indisponível.", "warn")
            if rows:
                self.log(f"Colunas disponíveis: {list(rows[0].keys())}", "muted")

        base = []
        for r in rows:
            # "Data de Geração" vem como MMDDAAAA
            raw_data = str(r.get("Data de Geração", "")).zfill(8)
            try:
                data_fmt = datetime.strptime(
                    raw_data[2:4] + "/" + raw_data[0:2] + "/" + raw_data[4:8],
                    "%d/%m/%Y"
                ).strftime("%d/%m/%Y")
            except ValueError:
                data_fmt = raw_data

            coop    = r.get("Cooperativa - Nome", r.get("Cooperativa", ""))
            conta   = r.get("ContaFinal", r.get("Conta Final", ""))
            formula = gerar_formula_contrato(coop, conta)

            flag_jud  = "Judicial" if r.get("Flag Judicial", "") == "S" else "Extrajudicial"
            flag_prej = "Prejuizo" if r.get("Flag Prejuízo", "") == "S" else "Ativo"
            dias_at   = r.get("Dias Atraso", 0)

            # Nome vindo da própria remessa — será mantido se a base de
            # telefones não trouxer nome para este contrato.
            nome_remessa = ""
            if col_nome_remessa:
                nome_remessa = limpar_valor_csv(r.get(col_nome_remessa, "")).strip()

            linha = {
                "TipoArquivo":     r.get("Tipo Arquivo", ""),
                "DataGeracao":     data_fmt,
                "NOME DEVEDOR":    nome_remessa,
                "OrigemNome":      "Remessa" if nome_remessa else "",
                "CPF/CNPJ":        r.get("CPF/CNPJ", ""),
                "ContaFinal":      conta,
                "ContratoFinal":   r.get("ContratoFinal", r.get("Contrato Final", "")),
                "FormulaContrato": formula,
                "Cooperativa":     coop,
                "FlagJudicial":    flag_jud,
                "FlagPrejuizo":    flag_prej,
                "FlagVIP":         r.get("Flag VIP", ""),
                "FaixaAtraso":     faixa_atraso(dias_at),
                "LinhaCredito":    r.get("Descrição Linha de Crédito", ""),
                "COD_CAD":         "",
                "FASE":            "",
                "HOT":             "",
                "ALTA PROBABILIDADE DE CONTATO":  "",
                "MEDIA PROBABILIDADE DE CONTATO": "",
            }
            base.append(linha)

        self.base = base

    # ── 3. Cruzar telefones ──────────────────────────────────────────────────
    # Prioridade do nome:
    #   1º  NOME DEVEDOR da base de telefones (se houver match e não estiver vazio)
    #   2º  coluna de nome da remessa (fallback)
    def _cruzar_telefones(self):
        if not self.tel_rows:
            self.log("Nenhum dado de telefone para cruzar.", "warn")
            return

        dict_tel = {}
        for row in self.tel_rows:
            contrato = str(row.get("CONTRATO", "")).strip()
            if contrato:
                dict_tel[contrato] = row

        encontrados = 0
        de_telefones = 0
        de_remessa = 0
        sem_nome = 0

        for linha in self.base:
            contrato = linha.get("FormulaContrato", "")

            if contrato in dict_tel:
                t = dict_tel[contrato]
                linha["COD_CAD"] = t.get("COD_CAD", "")
                linha["FASE"]    = t.get("FASE", "")
                linha["HOT"]     = t.get("HOT", "")
                linha["ALTA PROBABILIDADE DE CONTATO"]  = t.get("ALTA PROBABILIDADE DE CONTATO", "")
                linha["MEDIA PROBABILIDADE DE CONTATO"] = t.get("MEDIA PROBABILIDADE DE CONTATO", "")
                encontrados += 1

                nome_tel = str(t.get("NOME DEVEDOR", "") or "").strip()
                if nome_tel:
                    linha["NOME DEVEDOR"] = nome_tel
                    linha["OrigemNome"]   = "Telefones"
                    de_telefones += 1
                    continue

            # sem match, ou match com nome vazio → mantém o nome da remessa
            if str(linha.get("NOME DEVEDOR", "") or "").strip():
                linha["OrigemNome"] = "Remessa"
                de_remessa += 1
            else:
                linha["NOME DEVEDOR"] = ""
                linha["OrigemNome"]   = "Sem nome"
                sem_nome += 1

        self.log(f"Telefones cruzados: {encontrados} registros com match.", "ok")
        self.log(
            f"Nomes — Telefones: {de_telefones} | Remessa (fallback): {de_remessa} | Sem nome: {sem_nome}",
            "ok" if sem_nome == 0 else "warn"
        )

    # ── Melhores números ─────────────────────────────────────────────────────
    def _criar_melhores_numeros(self):
        celulares = 0
        for linha in self.base:
            hot   = limpa_numero(linha.get("HOT", ""))
            alta  = limpa_numero(linha.get("ALTA PROBABILIDADE DE CONTATO", ""))
            media = limpa_numero(linha.get("MEDIA PROBABILIDADE DE CONTATO", ""))

            melhor, obs1 = "", ""
            for num, label in [(hot, "HOT"), (alta, "ALTA"), (media, "MEDIA")]:
                if numero_valido(num):
                    melhor, obs1 = num, label
                    break

            segundo, obs2 = "", ""
            for num, label in [(hot, "HOT"), (alta, "ALTA"), (media, "MEDIA")]:
                if numero_valido(num) and label != obs1:
                    segundo, obs2 = num, label
                    break

            tipo1 = tipo_telefone(melhor)
            tipo2 = tipo_telefone(segundo)

            linha["Melhor Numero"]         = melhor
            linha["Observação"]            = obs1
            linha["Tipo Telefone"]         = tipo1
            linha["Segundo Melhor Numero"] = segundo
            linha["Observação 2"]          = obs2
            linha["Tipo Telefone 2"]       = tipo2

            if tipo1 == "Celular":
                linha["Melhor Celular"] = melhor
                celulares += 1
            elif tipo2 == "Celular":
                linha["Melhor Celular"] = segundo
                celulares += 1
            else:
                linha["Melhor Celular"] = "Somente Fixo"

        self.log(f"Melhores números criados. Celulares: {celulares}.", "ok")

    # ── 4. Financeiro ────────────────────────────────────────────────────────
    def _cruzar_financeiro(self):
        caminho = self._abrir_entrada("financeiro", "err")
        if not caminho:
            return

        headers, rows = ler_xlsx(caminho)
        dict_fin = {}
        try:
            ci_contrato   = col_index(headers, "NrContrato")
            ci_garantia   = col_index(headers, "DS_GARANTIA")
            ci_modalidade = col_index(headers, "DS_MODALIDADE")
            ci_divida1    = col_index(headers, "Carteira_Devedor_Maior")
            ci_divida2    = col_index(headers, "Carteira_Prejuizo")
            ci_gpocorr    = col_index(headers, "GP_OCORR")
            ci_nrcaso     = col_index(headers, "nrcaso")
        except KeyError as e:
            self.log(f"Coluna não encontrada no Financeiro: {e}", "err")
            return

        for r in rows:
            contrato = str(r.get(headers[ci_contrato], "")).strip()
            if contrato and contrato not in dict_fin:
                try:
                    divida = float(r.get(headers[ci_divida1]) or 0) + \
                             float(r.get(headers[ci_divida2]) or 0)
                except (ValueError, TypeError):
                    divida = 0.0
                dict_fin[contrato] = {
                    "Garantia":          r.get(headers[ci_garantia], ""),
                    "DS_MODALIDADE":     r.get(headers[ci_modalidade], ""),
                    "Total da Dívida":   divida,
                    "Classificação CPC": r.get(headers[ci_gpocorr], ""),
                    "nrcaso":            r.get(headers[ci_nrcaso], ""),
                }

        match = 0
        for linha in self.base:
            contrato = str(linha.get("ContratoFinal", "")).strip()
            if contrato in dict_fin:
                linha.update(dict_fin[contrato])
                match += 1

        self.log(f"Financeiro: {match} registros atualizados.", "ok")

    # ── 5. Pré-Judi ──────────────────────────────────────────────────────────
    def _cruzar_prejudi(self):
        caminho = self._abrir_entrada("prejudi")
        if not caminho:
            return

        headers, rows = ler_xlsx(caminho)
        try:
            ci_chave    = col_index(headers, "Chave")
            ci_fase     = col_index(headers, "Fase Cobrança")
            ci_processo = col_index(headers, "Nr Processo")
        except KeyError as e:
            self.log(f"Coluna não encontrada no PreJudi: {e}", "err")
            return

        dict_pj = {}
        for r in rows:
            chave = str(r.get(headers[ci_chave], "")).strip()
            if chave:
                dict_pj[chave] = {
                    "Pre Judi Fase Cobrança": r.get(headers[ci_fase], ""),
                    "Nr Processo":            r.get(headers[ci_processo], ""),
                }

        match = 0
        for linha in self.base:
            chave = str(linha.get("nrcaso", "")).strip()
            if chave in dict_pj:
                linha.update(dict_pj[chave])
                match += 1
            else:
                linha.setdefault("Pre Judi Fase Cobrança", "#N/D")
                linha.setdefault("Nr Processo", "#N/D")

        self.log(f"Pré-Judi: {match} registros com match.", "ok")

    # ── 6. Promessas ─────────────────────────────────────────────────────────
    def _verificar_promessas(self):
        caminho = self._abrir_entrada("promessas")
        if not caminho:
            return

        headers, rows = ler_xlsx(caminho)
        try:
            ci_coop = col_index(headers, "Cooperativa")
            ci_nrcc = col_index(headers, "nrcc")
        except KeyError as e:
            self.log(f"Coluna não encontrada em Promessas: {e}", "err")
            return

        dict_prom = set()
        for r in rows:
            formula = gerar_formula_contrato(
                r.get(headers[ci_coop], ""),
                r.get(headers[ci_nrcc], "")
            )
            if formula:
                dict_prom.add(formula)

        match = 0
        for linha in self.base:
            contrato = str(linha.get("FormulaContrato", "")).strip()
            if contrato in dict_prom:
                linha["Promessa"] = "Promessa"
                match += 1
            else:
                linha["Promessa"] = "#N/D"

        self.log(f"Promessas: {match} contratos encontrados.", "ok")

    # ── 7. Sem ação ───────────────────────────────────────────────────────────
    def _verificar_sem_acao(self):
        caminho = self._abrir_entrada("sem_acao")
        if not caminho:
            return

        headers, rows = ler_xlsx(caminho)
        try:
            ci_cad = col_index(headers, "Cadastro")
        except KeyError as e:
            self.log(f"Coluna não encontrada em SemAcao: {e}", "err")
            return

        dict_sem = {str(r.get(headers[ci_cad], "")).strip() for r in rows
                    if r.get(headers[ci_cad])}

        sem, com = 0, 0
        for linha in self.base:
            chave = str(linha.get("COD_CAD", "")).strip()
            if chave in dict_sem:
                linha["Acionamento"] = "Sem acionamento"
                sem += 1
            else:
                linha["Acionamento"] = "Com acionamento"
                com += 1

        self.log(f"Acionamento: {sem} sem / {com} com.", "ok")

    # ── 8. Cancelados/Quebrados ───────────────────────────────────────────────
    def _cruzar_cancelados(self):
        caminho = self._abrir_entrada("cancelados")
        if not caminho:
            return

        headers, rows = ler_xlsx(caminho)
        try:
            ci_coop = col_index(headers, "COOPERATIVA")
            ci_nrcc = col_index(headers, "nrcc")
        except KeyError as e:
            self.log(f"Coluna não encontrada em Cancelados: {e}", "err")
            return

        dict_can = set()
        for r in rows:
            formula = gerar_formula_contrato(
                r.get(headers[ci_coop], ""),
                r.get(headers[ci_nrcc], "")
            )
            if formula:
                dict_can.add(normaliza_contrato(formula))

        match = 0
        for linha in self.base:
            contrato = normaliza_contrato(linha.get("FormulaContrato", ""))
            if contrato in dict_can:
                linha["CanceladosQuebrados"] = "Cancelado ou Quebrado"
                match += 1
            else:
                linha["CanceladosQuebrados"] = "#N/D"

        self.log(f"Cancelados/Quebrados: {match} registros.", "ok")

    # ── 9. Colchão ────────────────────────────────────────────────────────────
    def _cruzar_colchao(self):
        caminho = self._abrir_entrada("colchao")
        if not caminho:
            return

        headers, rows = ler_xlsx(caminho)
        try:
            ci_coop = col_index(headers, "Cooperativa")
            ci_nrcc = col_index(headers, "nrcc")
        except KeyError as e:
            self.log(f"Coluna não encontrada em Colchão: {e}", "err")
            return

        dict_col = set()
        for r in rows:
            formula = gerar_formula_contrato(
                r.get(headers[ci_coop], ""),
                r.get(headers[ci_nrcc], "")
            )
            if formula:
                dict_col.add(normaliza_contrato(formula))

        match = 0
        for linha in self.base:
            contrato = normaliza_contrato(linha.get("FormulaContrato", ""))
            if contrato in dict_col:
                linha["COLCHÃO"] = "Colchao"
                match += 1
            else:
                linha["COLCHÃO"] = "#N/D"

        self.log(f"Colchão: {match} registros.", "ok")

    # ── 10. Vencidos Colchão ──────────────────────────────────────────────────
    def _cruzar_vencidos_colchao(self):
        caminho = self._abrir_entrada("vencidos_colchao")
        if not caminho:
            return

        headers, rows = ler_xlsx(caminho)
        try:
            ci_coop = col_index(headers, "Cooperativa")
            ci_nrcc = col_index(headers, "nrcc")
            ci_dt   = col_index(headers, "DT_VENCIMENTO")
        except KeyError as e:
            self.log(f"Coluna não encontrada em VencidosColchão: {e}", "err")
            return

        hoje = date.today()
        dict_venc = {}
        for r in rows:
            formula = gerar_formula_contrato(
                r.get(headers[ci_coop], ""),
                r.get(headers[ci_nrcc], "")
            )
            if not formula:
                continue
            dt_raw = r.get(headers[ci_dt])
            if isinstance(dt_raw, datetime):
                dt_raw = dt_raw.date()
            elif isinstance(dt_raw, date):
                pass
            else:
                try:
                    dt_raw = datetime.strptime(str(dt_raw), "%Y-%m-%d").date()
                except ValueError:
                    continue
            dias = (hoje - dt_raw).days
            if dias > 0:
                chave = normaliza_contrato(formula)
                dict_venc[chave] = dias

        match = 0
        for linha in self.base:
            contrato = normaliza_contrato(linha.get("FormulaContrato", ""))
            if str(linha.get("FASE", "")).upper() == "INA":
                linha["VencidosColchao"] = "#INA"
                linha["Dias de Atraso"]  = ""
            elif contrato in dict_venc:
                linha["VencidosColchao"] = "Colchão Vencido"
                linha["Dias de Atraso"]  = dict_venc[contrato]
                match += 1
            else:
                linha["VencidosColchao"] = "#N/D"
                linha["Dias de Atraso"]  = ""

        self.log(f"Vencidos Colchão: {match} registros.", "ok")

    # ── 11. Agendamentos ──────────────────────────────────────────────────────
    def _verificar_agendamentos(self):
        caminho = self._abrir_entrada("agendamentos")
        if not caminho:
            return

        try:
            rows_ag = []
            with open(caminho, encoding="utf-8-sig", errors="replace") as f:
                reader = csv.DictReader(f, delimiter=";")
                for row in reader:
                    rows_ag.append({k.strip().upper(): limpar_valor_csv(v)
                                    for k, v in row.items()})
        except Exception as e:
            self.log(f"Erro ao abrir arquivo de agendamentos: {e}", "err")
            return

        if not rows_ag:
            self.log("Arquivo de agendamentos vazio.", "warn")
            return

        colunas_necessarias = ["CONTRATO", "DATA PENDENCIA", "DE", "PARA"]
        ausentes = [c for c in colunas_necessarias if c not in rows_ag[0]]
        if ausentes:
            self.log(f"Colunas não encontradas em Agendamentos: {ausentes}", "err")
            self.log(f"Colunas disponíveis: {list(rows_ag[0].keys())}", "warn")
            return

        dict_ag = {}
        for row in rows_ag:
            contrato = limpa_numero(row.get("CONTRATO", ""))
            if len(contrato) > 9:
                contrato = contrato[-9:]
            if contrato:
                dict_ag[contrato] = (
                    row.get("DATA PENDENCIA", ""),
                    row.get("DE", ""),
                    row.get("PARA", ""),
                )

        match = 0
        for linha in self.base:
            contrato = limpa_numero(str(linha.get("FormulaContrato", "")))
            if len(contrato) > 9:
                contrato = contrato[-9:]
            if contrato and contrato in dict_ag:
                dt, de, para = dict_ag[contrato]
                linha["AGENDAMENTOS"]   = "Agendamento"
                linha["DATA PENDENCIA"] = dt
                linha["DE"]             = de
                linha["PARA"]           = para
                match += 1
            else:
                linha["AGENDAMENTOS"]   = "#N/D"
                linha["DATA PENDENCIA"] = ""
                linha["DE"]             = ""
                linha["PARA"]           = ""

        self.log(f"Agendamentos: {match} registros.", "ok")

    # ── 12. Exportar resultado ────────────────────────────────────────────────
    # Padrão: PASTA_REMESSA/{ano}/{MêsPTBR}/Resultado/Base_Principal_{dd}_{mm}_{yyyy}.xlsx
    def _exportar_resultado(self, caminho_completo: str = None) -> str:
        if not self.base:
            self.log("Base vazia, nada para exportar.", "warn")
            return ""

        if not caminho_completo:
            hoje = date.today()
            pasta = os.path.join(pasta_mes_saida(PASTA_REMESSA, hoje), "Resultado")
            nome_arquivo = f"Base_Principal_{hoje.strftime('%d_%m_%Y')}.xlsx"
            caminho_completo = os.path.join(pasta, nome_arquivo)

        os.makedirs(os.path.dirname(os.path.abspath(caminho_completo)), exist_ok=True)

        wb = Workbook()
        ws = wb.active
        ws.title = "Base Principal"

        # União de todas as chaves preservando a ordem de aparição —
        # evita perder colunas criadas apenas em algumas linhas.
        all_keys = []
        vistos = set()
        for linha in self.base:
            for k in linha.keys():
                if k not in vistos:
                    vistos.add(k)
                    all_keys.append(k)

        ws.append(all_keys)
        for linha in self.base:
            ws.append([linha.get(k, "") for k in all_keys])

        wb.save(caminho_completo)
        self._ultimo_caminho_saida = caminho_completo
        self.log(f"Arquivo salvo: {caminho_completo}", "ok")
        return caminho_completo


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="Gera o mailing estratégico do dia.")
    parser.add_argument("--verificar", action="store_true",
                        help="só confere os arquivos de entrada, sem processar")
    parser.add_argument("--saida", help="caminho do Excel de saída (opcional)")
    args = parser.parse_args(argv)

    if args.verificar:
        encontrados = diagnosticar_arquivos()
        return 0 if encontrados == len(ENTRADAS) else 1

    caminho = ProcessadorRemessa().executar_tudo(args.saida)
    return 0 if caminho else 1


if __name__ == "__main__":
    sys.exit(main())
