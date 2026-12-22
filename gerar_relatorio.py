"""Junta as planilhas soltas da clínica e gera o relatório do mês.

Uso: python gerar_relatorio.py            (mês mais recente da pasta entrada)
     python gerar_relatorio.py 2026-10    (um mês específico)
Saída: saida/relatorio_AAAA-MM.xlsx e docs/index.html
"""
import csv
import re
import sys
import unicodedata
from collections import Counter
from datetime import date, datetime
from html import escape
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

PASTA = Path(__file__).parent
MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro",
         "outubro", "novembro", "dezembro"]
AREAS = {"fisioterapia": "Fisioterapia", "nutricao": "Nutrição", "psicologia": "Psicologia"}
COLUNAS = {
    "codigo": ["codigo", "cod", "atendimento"],
    "data": ["data", "dia"],
    "paciente": ["paciente", "cod. paciente"],
    "situacao": ["situacao", "status", "compareceu?"],
    "valor": ["valor", "preco"],
}
SITUACOES = {
    "Realizado": ["realizada", "ok", "sim"],
    "Faltou": ["faltou", "falta", "nao"],
    "Cancelado": ["cancelada", "cancelado", "desmarcou"],
}


def simplificar(texto):
    texto = unicodedata.normalize("NFD", str(texto or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", texto).strip().lower()


def traduzir(valor, opcoes, arquivo):
    for certo, jeitos in opcoes.items():
        if simplificar(valor) in jeitos:
            return certo
    raise SystemExit(f"Não reconheci '{valor}' em {arquivo.name}. Corrija a planilha ou ensine o termo ao programa.")


def ler_valor(v):
    if isinstance(v, (int, float)):
        return float(v)
    return float(re.sub(r"[^\d,]", "", v).replace(",", "."))


def ler_data(v):
    return v.date() if isinstance(v, datetime) else datetime.strptime(v, "%d/%m/%Y").date()


def reais(v, centavos=False):
    texto = f"{abs(v):,.{2 if centavos else 0}f}".replace(",", "_").replace(".", ",").replace("_", ".")
    return ("-" if v < 0 else "") + "R$ " + texto


def juntar(mes):
    """Lê todos os arquivos do mês e devolve (atendimentos, despesas, quantidade de arquivos)."""
    entrada = PASTA / "entrada"
    agendas = sorted(entrada.glob(f"agenda_*_{mes}.xlsx"))
    arq_pagamentos, arq_despesas = entrada / f"pagamentos_{mes}.csv", entrada / f"despesas_{mes}.xlsx"
    if not agendas or not arq_pagamentos.exists() or not arq_despesas.exists():
        raise SystemExit(f"Faltam planilhas de {mes} na pasta entrada.")

    pagos = {}
    with open(arq_pagamentos, encoding="latin-1", newline="") as f:
        for r in csv.DictReader(f, delimiter=";"):
            # o mesmo atendimento exportado em dobro conta uma vez só
            pagos[int(r["Atendimento"])] = (ler_valor(r["Valor pago"]), r["Forma"])

    atendimentos = []
    for arquivo in agendas:
        area = arquivo.stem.split("_")[1]
        linhas = load_workbook(arquivo, data_only=True).active.iter_rows(values_only=True)
        titulos = [traduzir(t, COLUNAS, arquivo) for t in next(linhas)]
        for linha in linhas:
            if linha[0] is None:
                continue
            r = dict(zip(titulos, linha))
            pago, forma = pagos.get(r["codigo"], (0.0, ""))
            atendimentos.append({
                "codigo": r["codigo"], "data": ler_data(r["data"]), "area": AREAS.get(area, area.capitalize()),
                "paciente": r["paciente"], "situacao": traduzir(r["situacao"], SITUACOES, arquivo),
                "valor": ler_valor(r["valor"]), "pago": pago, "forma": forma})
    atendimentos.sort(key=lambda a: (a["data"], a["codigo"]))

    linhas = load_workbook(arq_despesas, data_only=True).active.iter_rows(min_row=2, values_only=True)
    despesas = [(nome, ler_valor(v)) for nome, v in linhas if nome and simplificar(nome) != "total"]
    return atendimentos, despesas, len(agendas) + 2


def calcular(atendimentos, despesas):
    por = lambda s: [a for a in atendimentos if a["situacao"] == s]
    realizados, faltas = por("Realizado"), por("Faltou")
    a_cobrar = [a for a in realizados if a["pago"] < a["valor"]]
    recebido, gasto = sum(a["pago"] for a in atendimentos), sum(v for _, v in despesas)
    areas = {}
    for a in atendimentos:
        r = areas.setdefault(a["area"], {"realizados": 0, "faltas": 0, "recebido": 0.0, "a_cobrar": 0.0})
        r["realizados"] += a["situacao"] == "Realizado"
        r["faltas"] += a["situacao"] == "Faltou"
        r["recebido"] += a["pago"]
    for a in a_cobrar:
        areas[a["area"]]["a_cobrar"] += a["valor"] - a["pago"]
    return {
        "realizados": len(realizados), "faltas": len(faltas), "cancelados": len(por("Cancelado")),
        "taxa_faltas": len(faltas) / (len(realizados) + len(faltas)),
        "perdido_faltas": sum(a["valor"] for a in faltas),
        "recebido": recebido, "despesas": gasto, "resultado": recebido - gasto,
        "a_cobrar": sum(a["valor"] - a["pago"] for a in a_cobrar), "lista_cobrar": a_cobrar,
        "areas": dict(sorted(areas.items(), key=lambda x: -x[1]["recebido"])),
        "faltas_dia": Counter(a["data"].weekday() for a in faltas),
    }


def escrever_excel(caminho, mes_nome, n, atendimentos, despesas):
    livro = Workbook()
    negrito, faixa = Font(bold=True), PatternFill("solid", fgColor="DCE9FA")

    def tabela(aba, linha, titulos, linhas, moeda=()):
        for c, titulo in enumerate(titulos, 1):
            celula = aba.cell(linha, c, titulo)
            celula.font, celula.fill = negrito, faixa
        for i, valores in enumerate(linhas, linha + 1):
            for c, valor in enumerate(valores, 1):
                celula = aba.cell(i, c, valor)
                if c in moeda:
                    celula.number_format = '"R$" #,##0.00'
                elif isinstance(valor, date):
                    celula.number_format = "dd/mm/yyyy"
        for c in range(1, len(titulos) + 1):
            aba.column_dimensions[get_column_letter(c)].width = 24 if c == 1 else 17

    resumo = livro.active
    resumo.title = "Resumo"
    resumo["A1"], resumo["A1"].font = f"Relatório de {mes_nome} (dados fictícios)", Font(bold=True, size=15)
    tabela(resumo, 3, ["Dinheiro", "Valor"], [
        ["Recebido", n["recebido"]], ["Despesas", n["despesas"]],
        ["Resultado", n["resultado"]], ["A cobrar", n["a_cobrar"]]], moeda=(2,))
    tabela(resumo, 9, ["Agenda", "Quantidade"], [
        ["Realizados", n["realizados"]], ["Faltas", n["faltas"]], ["Cancelados", n["cancelados"]]])
    tabela(resumo, 14, ["Área", "Recebido", "A cobrar", "Realizados", "Faltas"], [
        [a, r["recebido"], r["a_cobrar"], r["realizados"], r["faltas"]] for a, r in n["areas"].items()], moeda=(2, 3))
    grafico = BarChart()
    grafico.type, grafico.title, grafico.legend = "bar", "Recebido por área", None
    fim = 14 + len(n["areas"])
    grafico.add_data(Reference(resumo, min_col=2, min_row=15, max_row=fim))
    grafico.set_categories(Reference(resumo, min_col=1, min_row=15, max_row=fim))
    grafico.x_axis.delete = grafico.y_axis.delete = False
    grafico.x_axis.scaling.orientation = "maxMin"
    grafico.y_axis.scaling.min, grafico.y_axis.majorGridlines = 0, None
    grafico.y_axis.number_format = '"R$" #,##0'
    grafico.height, grafico.width = 7, 18
    resumo.add_chart(grafico, f"A{fim + 3}")

    tabela(livro.create_sheet("A cobrar"), 1, ["Atendimento", "Data", "Área", "Paciente", "Valor em aberto"], [
        [a["codigo"], a["data"], a["area"], a["paciente"], a["valor"] - a["pago"]] for a in n["lista_cobrar"]], moeda=(5,))
    tabela(livro.create_sheet("Atendimentos"), 1,
           ["Atendimento", "Data", "Área", "Paciente", "Situação", "Valor", "Pago", "Forma"],
           [[a["codigo"], a["data"], a["area"], a["paciente"], a["situacao"], a["valor"], a["pago"], a["forma"]]
            for a in atendimentos], moeda=(6, 7))
    tabela(livro.create_sheet("Despesas"), 1, ["Despesa", "Valor"], despesas, moeda=(2,))
    for aba in livro.worksheets[1:]:
        aba.freeze_panes = "A2"
        aba.auto_filter.ref = aba.dimensions
    livro.save(caminho)


def escrever_pagina(caminho, mes_nome, n, antes, despesas, arquivos):
    def variacao(chave, subir_e_bom=True):
        if not antes:
            return ""
        d = n[chave] / antes["n"][chave] - 1
        if abs(d) < 0.005:
            return f'Praticamente igual a {antes["nome"]}'
        bom = (d >= 0) == subir_e_bom
        return f'<b class="{"bom" if bom else "ruim"}">{"▲" if d >= 0 else "▼"} {abs(d):.0%}</b> em relação a {antes["nome"]}'

    def barras(itens):
        maior = max(v for _, v in itens)
        return "".join(f'<div class="barra"><span>{escape(nome)}</span><div><i style="width:calc((100% - 90px) * {v / maior:.3f})"></i>'
                       f"<b>{reais(v)}</b></div></div>" for nome, v in itens)

    dias = ["segunda", "terça", "quarta", "quinta", "sexta"]
    pior_dia, qtd = n["faltas_dia"].most_common(1)[0]
    linhas = "".join(
        f'<tr><td>{a["codigo"]}</td><td>{a["data"]:%d/%m}</td><td>{escape(a["area"])}</td><td>{escape(a["paciente"])}</td>'
        f'<td class="d">{reais(a["valor"] - a["pago"], True)}</td></tr>' for a in n["lista_cobrar"])
    troca = {
        "MES": mes_nome, "ARQUIVOS": str(arquivos),
        "RECEBIDO": reais(n["recebido"]), "V_RECEBIDO": variacao("recebido"),
        "DESPESAS": reais(n["despesas"]), "V_DESPESAS": variacao("despesas", subir_e_bom=False),
        "RESULTADO": reais(n["resultado"]), "V_RESULTADO": variacao("resultado"),
        "N_COBRAR": str(len(n["lista_cobrar"])), "A_COBRAR": reais(n["a_cobrar"]),
        "FALTAS": str(n["faltas"]), "TAXA": f'{n["taxa_faltas"]:.0%}', "PERDIDO": reais(n["perdido_faltas"]),
        "PIOR_DIA": dias[pior_dia], "QTD_DIA": str(qtd),
        "G_AREAS": barras([(a, r["recebido"]) for a, r in n["areas"].items()]),
        "G_DESPESAS": barras(sorted(despesas, key=lambda d: -d[1])), "LINHAS": linhas,
    }
    pagina = (PASTA / "modelo_relatorio.html").read_text(encoding="utf-8")
    caminho.write_text(re.sub(r"\{\{(\w+)\}\}", lambda m: troca[m.group(1)], pagina), encoding="utf-8")


def main():
    meses = sorted({a.stem[-7:] for a in (PASTA / "entrada").glob("pagamentos_*.csv")})
    if not meses:
        raise SystemExit("A pasta entrada está vazia. Rode antes: python gerar_dados_ficticios.py")
    mes = sys.argv[1] if len(sys.argv) > 1 else meses[-1]
    nome = lambda m: f"{MESES[int(m[5:]) - 1]} de {m[:4]}"

    atendimentos, despesas, arquivos = juntar(mes)
    n = calcular(atendimentos, despesas)
    anteriores = [m for m in meses if m < mes]
    antes = None
    if anteriores:
        a, d, _ = juntar(anteriores[-1])
        antes = {"nome": MESES[int(anteriores[-1][5:]) - 1], "n": calcular(a, d)}

    (PASTA / "saida").mkdir(exist_ok=True)
    escrever_excel(PASTA / "saida" / f"relatorio_{mes}.xlsx", nome(mes), n, atendimentos, despesas)
    escrever_pagina(PASTA / "docs" / "index.html", nome(mes), n, antes, despesas, arquivos)
    print(f"Relatório de {nome(mes)} pronto, juntando {arquivos} arquivos e {len(atendimentos)} agendamentos.")
    print(f"Recebido {reais(n['recebido'])}, despesas {reais(n['despesas'])}, resultado {reais(n['resultado'])}.")
    print(f"{len(n['lista_cobrar'])} atendimentos sem pagamento: {reais(n['a_cobrar'])} a cobrar.")


if __name__ == "__main__":
    main()
