# -*- coding: utf-8 -*-
"""
gerar_dados_exemplo.py
======================
Gera as 10 bases de entrada com dados FICTÍCIOS, já nas pastas e com os
nomes que o processamento procura, datadas de hoje (o app aceita arquivos
de até 10 dias atrás, então gere de novo se os exemplos ficarem velhos).

Escreve sempre em ./exemplos (ou na pasta de --pasta), nunca nas pastas
configuradas no .env, para não misturar dado fictício com dado real.

Uso:
    python gerar_dados_exemplo.py
    python gerar_dados_exemplo.py --contratos 2000 --pasta exemplos
"""

import argparse
import csv
import os
import random
from datetime import date, datetime, timedelta

from openpyxl import Workbook

import processamento as p

COOPERATIVAS = list(p.COOP_CODIGOS)
LINHAS_CREDITO = ["CRÉDITO PESSOAL", "CHEQUE ESPECIAL", "FINANCIAMENTO DE VEÍCULO",
                  "CAPITAL DE GIRO", "CARTÃO DE CRÉDITO"]
GARANTIAS = ["SEM GARANTIA", "AVAL", "VEÍCULO", "IMÓVEL"]
MODALIDADES = ["EMPRÉSTIMO", "FINANCIAMENTO", "LIMITE"]
FASES_TEL = ["ATIVO", "ACORDO", "NEGOCIAÇÃO", "INA"]
FASES_PREJUDI = ["NOTIFICAÇÃO", "PROTESTO", "AJUIZAMENTO"]


def _digito(numeros, pesos):
    resto = sum(n * p for n, p in zip(numeros, pesos)) % 11
    return 0 if resto < 2 else 11 - resto


def gerar_cpf(rnd):
    base = [rnd.randint(0, 9) for _ in range(9)]
    d1 = _digito(base, range(10, 1, -1))
    d2 = _digito(base + [d1], range(11, 1, -1))
    return "".join(map(str, base + [d1, d2]))


def celular(seq):
    """Celular fictício: DDD 00 (inexistente) + 9 + sequência."""
    return f"009{seq:08d}"


def fixo(seq):
    return f"003{seq:07d}"


def caminho_entrada(pasta_exemplos, chave, d):
    """Caminho onde o processamento vai procurar o arquivo desta entrada."""
    e = p.ENTRADAS[chave]
    raizes = {"controle": "controle", "remessa": "remessas", "financeiro": "financeiro"}
    raiz = os.path.join(pasta_exemplos, raizes[e.raiz])
    if chave == "remessa":
        return os.path.join(p.caminho_mes(raiz, d), "Remessa", f"remessa_{d:%d.%m.%Y}.csv")
    if e.subpasta:
        raiz = os.path.join(raiz, e.subpasta)
    return os.path.join(p.caminho_mes(raiz, d), p.aplicar_data(e.modelo, d))


def gravar_csv(caminho, cabecalho, linhas):
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    with open(caminho, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(cabecalho)
        w.writerows(linhas)


def gravar_xlsx(caminho, cabecalho, linhas):
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.append(cabecalho)
    for linha in linhas:
        ws.append(linha)
    wb.save(caminho)


def gerar(pasta_exemplos="exemplos", contratos=400, seed=42, d=None) -> dict:
    """
    Gera os arquivos e devolve um gabarito: para cada base, quais contratos
    deveriam casar com ela. Os testes usam esse gabarito.
    """
    d = d or date.today()
    rnd = random.Random(seed)

    base = []
    contas_usadas = set()
    for i in range(1, contratos + 1):
        coop = rnd.choice(COOPERATIVAS)
        conta = rnd.randint(100000, 9999999)
        while (coop, conta) in contas_usadas:
            conta = rnd.randint(100000, 9999999)
        contas_usadas.add((coop, conta))
        base.append({
            "seq": i,
            "coop": coop,
            "conta": str(conta),
            "contrato": str(rnd.randint(100000000, 999999999)),
            "formula": p.COOP_CODIGOS[coop] + str(conta).zfill(8),
            "cpf": gerar_cpf(rnd),
            "nome": f"CLIENTE EXEMPLO {i:05d}",
            "cod_cad": str(500000 + i),
            "nrcaso": str(900000 + i),
        })

    def amostra(fracao, origem=None):
        origem = base if origem is None else origem
        return rnd.sample(origem, max(1, int(len(origem) * fracao)))

    gabarito = {}

    # 2. Remessa (Data de Geração em MMDDAAAA, D-2)
    geracao = d - timedelta(days=2)
    gravar_csv(
        caminho_entrada(pasta_exemplos, "remessa", d),
        ["Tipo Arquivo", "Data de Geração", "Nome", "CPF/CNPJ", "Cooperativa - Nome",
         "ContaFinal", "ContratoFinal", "Flag Judicial", "Flag Prejuízo", "Flag VIP",
         "Dias Atraso", "Descrição Linha de Crédito"],
        [["REMESSA", geracao.strftime("%m%d%Y"), c["nome"], f'="{c["cpf"]}"',
          c["coop"].title(), c["conta"], c["contrato"],
          rnd.choice("SN"), rnd.choice("SN"), "S" if rnd.random() < 0.05 else "N",
          rnd.randint(5, 2500), rnd.choice(LINHAS_CREDITO)] for c in base],
    )

    # 1. Telefones: ~85% dos contratos; parte sem nome, parte sem celular
    tel = amostra(0.85)
    gabarito["telefones"] = {c["formula"] for c in tel}
    gabarito["fase"] = {}
    linhas = []
    for c in tel:
        s = c["seq"]
        fase = rnd.choice(FASES_TEL)
        gabarito["fase"][c["formula"]] = fase
        linhas.append([
            c["formula"], c["cod_cad"], fase,
            celular(s) if rnd.random() < 0.7 else "",
            fixo(s) if rnd.random() < 0.6 else "",
            celular(s + 50000) if rnd.random() < 0.4 else "",
            "" if rnd.random() < 0.1 else c["nome"],
        ])
    gravar_csv(caminho_entrada(pasta_exemplos, "telefones", d),
               ["CONTRATO", "COD_CAD", "FASE", "HOT", "ALTA PROBABILIDADE DE CONTATO",
                "MEDIA PROBABILIDADE DE CONTATO", "NOME DEVEDOR"], linhas)

    # 3. Financeiro: ~90%
    fin = amostra(0.90)
    gabarito["financeiro"] = {c["contrato"] for c in fin}
    gravar_xlsx(caminho_entrada(pasta_exemplos, "financeiro", d),
                ["NrContrato", "DS_GARANTIA", "DS_MODALIDADE", "Carteira_Devedor_Maior",
                 "Carteira_Prejuizo", "GP_OCORR", "nrcaso"],
                [[c["contrato"], rnd.choice(GARANTIAS), rnd.choice(MODALIDADES),
                  round(rnd.uniform(500, 90000), 2), round(rnd.uniform(0, 20000), 2),
                  rnd.choice(["CPC", "NÃO CPC"]), c["nrcaso"]] for c in fin])

    # 4. Pré-Judi: ~30% dos que estão no financeiro (liga pelo nrcaso)
    pj = amostra(0.30, fin)
    gabarito["prejudi"] = {c["contrato"] for c in pj}
    gravar_xlsx(caminho_entrada(pasta_exemplos, "prejudi", d),
                ["Chave", "Fase Cobrança", "Nr Processo"],
                [[c["nrcaso"], rnd.choice(FASES_PREJUDI),
                  f"{c['seq']:07d}-00.{d.year}.8.99.0001"] for c in pj])

    # 5. Promessas: ~10%
    prom = amostra(0.10)
    gabarito["promessas"] = {c["formula"] for c in prom}
    gravar_xlsx(caminho_entrada(pasta_exemplos, "promessas", d),
                ["Cooperativa", "nrcc"], [[c["coop"].title(), c["conta"]] for c in prom])

    # 6. Sem ação: ~25% dos que têm telefone (liga pelo código do cadastro)
    sem = amostra(0.25, tel)
    gabarito["sem_acao"] = {c["formula"] for c in sem}
    gravar_xlsx(caminho_entrada(pasta_exemplos, "sem_acao", d),
                ["Cadastro"], [[c["cod_cad"]] for c in sem])

    # 7. Cancelados/Quebrados: ~8%
    can = amostra(0.08)
    gabarito["cancelados"] = {c["formula"] for c in can}
    gravar_xlsx(caminho_entrada(pasta_exemplos, "cancelados", d),
                ["COOPERATIVA", "nrcc"], [[c["coop"], c["conta"]] for c in can])

    # 8. Colchão: ~15%
    col = amostra(0.15)
    gabarito["colchao"] = {c["formula"] for c in col}
    gravar_xlsx(caminho_entrada(pasta_exemplos, "colchao", d),
                ["Cooperativa", "nrcc"], [[c["coop"].title(), c["conta"]] for c in col])

    # 9. Vencidos colchão: ~40% do colchão, vencidos entre 1 e 90 dias
    venc = amostra(0.40, col)
    gabarito["vencidos_colchao"] = {c["formula"] for c in venc}
    gravar_xlsx(caminho_entrada(pasta_exemplos, "vencidos_colchao", d),
                ["Cooperativa", "nrcc", "DT_VENCIMENTO"],
                [[c["coop"].title(), c["conta"],
                  datetime.combine(d - timedelta(days=rnd.randint(1, 90)), datetime.min.time())]
                 for c in venc])

    # 10. Agendamentos: ~12%
    ag = amostra(0.12)
    gabarito["agendamentos"] = {c["formula"] for c in ag}
    gravar_csv(caminho_entrada(pasta_exemplos, "agendamentos", d),
               ["CONTRATO", "DATA PENDENCIA", "DE", "PARA"],
               [[c["formula"], (d + timedelta(days=rnd.randint(0, 10))).strftime("%d/%m/%Y"),
                 f"OPERADOR {rnd.randint(1, 15):02d}", f"OPERADOR {rnd.randint(1, 15):02d}"]
                for c in ag])

    gabarito["contratos"] = base
    return gabarito


def main():
    parser = argparse.ArgumentParser(description="Gera as bases de entrada fictícias.")
    parser.add_argument("--pasta", default="exemplos")
    parser.add_argument("--contratos", type=int, default=400)
    parser.add_argument("--seed", type=int, default=42)
    args = parser.parse_args()

    g = gerar(args.pasta, args.contratos, args.seed)
    print(f"Bases geradas em '{args.pasta}' para {date.today():%d/%m/%Y}:")
    for chave, entrada in p.ENTRADAS.items():
        qtd = len(g["contratos"]) if chave == "remessa" else len(g[chave])
        print(f"  {entrada.rotulo:<22} {qtd} registros")


if __name__ == "__main__":
    main()
