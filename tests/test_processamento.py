# -*- coding: utf-8 -*-
import os
import sys
from datetime import date, timedelta
from pathlib import Path

import pytest
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import gerar_dados_exemplo  # noqa: E402
import processamento as p  # noqa: E402


# ── Regras de negócio ─────────────────────────────────────────────────────────

def test_formula_contrato():
    assert p.gerar_formula_contrato("Cooperativa Alfa", "1234") == "000100001234"
    assert p.gerar_formula_contrato('="COOPERATIVA BETA"', "1234.0") == "000200001234"
    assert p.gerar_formula_contrato("Cooperativa Inexistente", "1234") == ""
    assert p.gerar_formula_contrato("Cooperativa Alfa", "") == ""


@pytest.mark.parametrize("dias, faixa", [
    (0, "0 a 180"), (180, "0 a 180"), (181, "181 a 360"), (720, "541 a 720"),
    (1800, "1081 a 1800"), (1801, "Acima de 1800"), ("x", ""),
])
def test_faixa_atraso(dias, faixa):
    assert p.faixa_atraso(dias) == faixa


@pytest.mark.parametrize("numero, tipo", [
    ("(00) 91234-5678", "Celular"), ("0031234567", "Fixo"), ("123", "Invalido"), ("", ""),
])
def test_tipo_telefone(numero, tipo):
    assert p.tipo_telefone(numero) == tipo


def test_limpar_valor_csv():
    assert p.limpar_valor_csv('="00123"') == "00123"
    assert p.limpar_valor_csv(" 'abc' ") == "abc"


def test_melhores_numeros_prioridade():
    proc = p.ProcessadorRemessa(log_callback=lambda *a: None)
    proc.base = [{"HOT": "", "ALTA PROBABILIDADE DE CONTATO": "0031234567",
                  "MEDIA PROBABILIDADE DE CONTATO": "00912345678"}]
    proc._criar_melhores_numeros()
    linha = proc.base[0]
    assert (linha["Melhor Numero"], linha["Observação"]) == ("0031234567", "ALTA")
    assert (linha["Segundo Melhor Numero"], linha["Observação 2"]) == ("00912345678", "MEDIA")
    assert linha["Melhor Celular"] == "00912345678"


def test_busca_volta_ate_o_limite_de_dias(tmp_path):
    ontem = date.today() - timedelta(days=3)
    pasta = Path(p.caminho_mes(str(tmp_path), ontem))
    pasta.mkdir(parents=True)
    arquivo = pasta / p.aplicar_data("Base_{dd}_{mm}_{yyyy}.xlsx", ontem)
    arquivo.write_text("x")
    assert p.buscar_arquivo_recente(str(tmp_path), "Base_{dd}_{mm}_{yyyy}.xlsx") == str(arquivo)
    assert p.buscar_arquivo_recente(str(tmp_path), "Base_{dd}_{mm}_{yyyy}.xlsx", dias_atras=2) is None


# ── Fluxo completo com as bases fictícias ─────────────────────────────────────

@pytest.fixture
def resultado(tmp_path, monkeypatch):
    exemplos = tmp_path / "exemplos"
    gabarito = gerar_dados_exemplo.gerar(str(exemplos), contratos=300, seed=7)
    monkeypatch.setattr(p, "PASTA_CONTROLE", str(exemplos / "controle"))
    monkeypatch.setattr(p, "PASTA_REMESSA", str(exemplos / "remessas"))
    monkeypatch.setattr(p, "PASTA_FINANCEIRO", str(exemplos / "financeiro"))

    proc = p.ProcessadorRemessa(log_callback=lambda *a: None)
    saida = proc.executar_tudo(str(tmp_path / "Base_Principal.xlsx"))
    return proc, gabarito, saida


def test_encontra_todas_as_entradas(resultado):
    assert all(ok for _, ok, _ in p.verificar_arquivos_entrada())


def test_cruzamentos_batem_com_o_gabarito(resultado):
    proc, g, _ = resultado
    por_formula = {linha["FormulaContrato"]: linha for linha in proc.base}
    assert len(proc.base) == len(g["contratos"])

    def marcados(coluna, valor):
        return {f for f, linha in por_formula.items() if linha.get(coluna) == valor}

    assert {f for f, l in por_formula.items() if l["COD_CAD"]} == g["telefones"]
    assert {l["ContratoFinal"] for l in proc.base if "nrcaso" in l} == g["financeiro"]
    assert {l["ContratoFinal"] for l in proc.base
            if l["Nr Processo"] != "#N/D"} == g["prejudi"]
    assert marcados("Promessa", "Promessa") == g["promessas"]
    assert marcados("Acionamento", "Sem acionamento") == g["sem_acao"]
    assert marcados("CanceladosQuebrados", "Cancelado ou Quebrado") == g["cancelados"]
    assert marcados("COLCHÃO", "Colchao") == g["colchao"]
    assert marcados("AGENDAMENTOS", "Agendamento") == g["agendamentos"]

    # fase INA tem prioridade sobre colchão vencido
    esperado_venc = {f for f in g["vencidos_colchao"] if g["fase"].get(f) != "INA"}
    assert marcados("VencidosColchao", "Colchão Vencido") == esperado_venc


def test_excel_de_saida(resultado):
    proc, g, saida = resultado
    ws = load_workbook(saida, read_only=True)["Base Principal"]
    linhas = list(ws.iter_rows(values_only=True))
    cabecalho = linhas[0]
    for coluna in ("FormulaContrato", "Melhor Numero", "Total da Dívida", "Promessa",
                   "Acionamento", "COLCHÃO", "VencidosColchao", "AGENDAMENTOS"):
        assert coluna in cabecalho
    assert len(linhas) - 1 == len(g["contratos"])
    assert os.path.basename(saida) == "Base_Principal.xlsx"
