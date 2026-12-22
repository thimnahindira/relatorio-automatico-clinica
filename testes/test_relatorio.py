"""Confere o relatório contra os números com que os dados foram criados. Uso: python -m unittest discover testes"""
import json
import sys
import unittest
from pathlib import Path

RAIZ = Path(__file__).parent.parent
sys.path.insert(0, str(RAIZ))
from gerar_relatorio import calcular, juntar  # noqa: E402


class TestRelatorio(unittest.TestCase):
    def test_bate_com_o_gabarito(self):
        gabarito = json.loads((RAIZ / "testes" / "gabarito.json").read_text(encoding="utf-8"))
        for mes, certo in gabarito.items():
            atendimentos, despesas, _ = juntar(mes)
            n = calcular(atendimentos, despesas)
            for chave, valor in certo.items():
                self.assertAlmostEqual(n[chave], valor, msg=f"{mes} {chave}")


if __name__ == "__main__":
    unittest.main()
