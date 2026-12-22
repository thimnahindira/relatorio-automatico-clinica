"""Cria as planilhas soltas do exemplo. Tudo é inventado, e não há nome de paciente, só código.

Para cada mês são cinco arquivos, como numa clínica pequena: uma agenda por
profissional, os pagamentos exportados do banco/maquininha e as despesas.
"""
import csv
import json
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook

PASTA = Path(__file__).parent
MESES = [(2026, 10), (2026, 11)]
FORMAS = ["Pix", "Cartão", "Dinheiro"]

# cada profissional monta a própria agenda, com seus títulos e seu jeito de marcar presença
PROFISSIONAIS = {
    "fisioterapia": {"preco": 140, "dia": 6, "titulos": ["Código", "Data", "Paciente", "Situação", "Valor"],
                     "situacao": {"ok": ["Realizada", "realizada"], "falta": ["Faltou"], "cancelada": ["Cancelada"]}},
    "nutricao": {"preco": 180, "dia": 4, "titulos": ["cod", "dia", "cód. paciente", "status", "preço"],
                 "situacao": {"ok": ["OK", "ok"], "falta": ["falta", "FALTA"], "cancelada": ["desmarcou"]}},
    "psicologia": {"preco": 160, "dia": 5, "titulos": ["ATENDIMENTO", "DATA", "PACIENTE", "COMPARECEU?", "VALOR"],
                   "situacao": {"ok": ["Sim", "sim"], "falta": ["Não", "nao"], "cancelada": ["Cancelado"]}},
}
DESPESAS = [("Repasse à equipe", 18400), ("Aluguel", 6200), ("Recepção", 3900), ("Energia e água", 780), ("Internet e telefone", 260),
            ("Material de consumo", 940), ("Contabilidade", 650), ("Divulgação", 800)]


def reais(v):
    return "R$ " + f"{v:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")


def main():
    random.seed(11)
    (PASTA / "entrada").mkdir(exist_ok=True)
    gabarito, codigo = {}, 5000
    for ano, mes in MESES:
        sufixo, pagamentos = f"{ano}-{mes:02d}", []
        g = gabarito[sufixo] = {"realizados": 0, "faltas": 0, "cancelados": 0, "recebido": 0, "a_cobrar": 0}
        for nome, p in PROFISSIONAIS.items():
            livro = Workbook()
            aba = livro.active
            aba.title = "Agenda"
            aba.append(p["titulos"])
            dia = date(ano, mes, 1)
            while dia.month == mes:
                if dia.weekday() < 5:
                    for _ in range(max(1, round(random.gauss(p["dia"], 1)))):
                        codigo += 1
                        chance_falta = 0.17 if dia.weekday() == 0 else 0.09
                        tipo = random.choices(["ok", "falta", "cancelada"], [0.95 - chance_falta, chance_falta, 0.05])[0]
                        data = random.choice([dia, dia.strftime("%d/%m/%Y")])
                        valor = random.choice([p["preco"], reais(p["preco"])])
                        aba.append([codigo, data, f"P{random.randint(1, 140):03d}",
                                    random.choice(p["situacao"][tipo]), valor])
                        g[{"ok": "realizados", "falta": "faltas", "cancelada": "cancelados"}[tipo]] += 1
                        if tipo == "ok":
                            if random.random() < (0.06 if mes == 10 else 0.08):
                                g["a_cobrar"] += p["preco"]  # atendeu e ninguém percebeu que não pagou
                            else:
                                g["recebido"] += p["preco"]
                                pago = dia + timedelta(days=random.choice([0, 0, 0, 1, 2]))
                                pagamentos.append([pago.strftime("%d/%m/%Y"), codigo, random.choice(FORMAS),
                                                   f"{p['preco']:.2f}".replace(".", ",")])
                dia += timedelta(days=1)
            for celulas in aba.iter_rows(min_row=2, min_col=2, max_col=2):
                celulas[0].number_format = "dd/mm/yyyy"
            livro.save(PASTA / "entrada" / f"agenda_{nome}_{sufixo}.xlsx")

        pagamentos.sort(key=lambda r: r[1])
        for i in (20, 90):  # pagamentos exportados em dobro
            pagamentos.insert(i, pagamentos[i])
        with open(PASTA / "entrada" / f"pagamentos_{sufixo}.csv", "w", newline="", encoding="latin-1") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(["Data pgto", "Atendimento", "Forma", "Valor pago"])
            w.writerows(pagamentos)

        livro = Workbook()
        aba = livro.active
        aba.title = "Despesas"
        aba.append(["Despesa", "Valor"])
        g["despesas"] = 0
        for nome, valor in DESPESAS:
            valor = valor if valor > 3000 else round(valor * random.uniform(0.92, 1.12))
            g["despesas"] += valor
            aba.append([nome, random.choice([valor, reais(valor)])])
        aba.append(["TOTAL", g["despesas"]])
        livro.save(PASTA / "entrada" / f"despesas_{sufixo}.xlsx")

    (PASTA / "testes" / "gabarito.json").write_text(json.dumps(gabarito, indent=2), encoding="utf-8")
    print(f"{len(list((PASTA / 'entrada').iterdir()))} arquivos criados na pasta entrada.")


if __name__ == "__main__":
    main()
