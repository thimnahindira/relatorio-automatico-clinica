# Relatório automático de uma clínica

Cinco planilhas soltas viram um relatório pronto, com um comando.

> **Projeto de demonstração.** A Clínica Vila Serena não existe. Todos os atendimentos e valores foram inventados para este exemplo, que não é trabalho feito para cliente. Os pacientes aparecem só por código, sem nome.

![Das planilhas soltas ao relatório pronto](docs/img/capa.png)

**[Abrir o relatório de exemplo](https://thimnahindira.github.io/relatorio-automatico-clinica/)** · **[Baixar a versão em Excel](saida/relatorio_2026-11.xlsx)**

## O problema

Em muita clínica pequena, cada profissional tem a sua agenda, os pagamentos ficam em outro arquivo e as despesas em mais um. No fim do mês alguém copia e cola tudo, e o que não bate passa despercebido.

## O que a automação faz

1. Lê as agendas de cada profissional, os pagamentos e as despesas, mesmo com colunas e termos diferentes ("Realizada", "OK" e "Sim" viram a mesma coisa).
2. Cruza cada atendimento com o seu pagamento e ignora pagamentos exportados em dobro.
3. Monta o relatório do mês em página web e em Excel, comparando com o mês anterior.

## O que o relatório mostra

- Quanto entrou, quanto saiu e o que sobrou
- **Quem foi atendido e ainda não pagou**, com a lista pronta para cobrar
- Quantas faltas aconteceram, quanto elas custaram e em que dia mais acontecem
- Quanto cada área recebeu e para onde foi o dinheiro

## Para quem quer rodar

Precisa de Python 3.10 ou mais novo.

```bash
pip install -r requirements.txt
python gerar_relatorio.py            # mês mais recente
python gerar_relatorio.py 2026-10    # um mês específico
python -m unittest discover testes   # confere os números
```

| Arquivo | Para que serve |
|---|---|
| `entrada/` | As planilhas soltas, do jeito que chegam |
| `gerar_relatorio.py` | Junta tudo e gera o relatório |
| `saida/` | Os relatórios em Excel |
| `docs/index.html` | O relatório em página web |
| `gerar_dados_ficticios.py` | Cria os dados inventados |

Se aparecer um termo que o programa não conhece, ele para e avisa em qual planilha está, em vez de adivinhar.

Feito por [Thimná Hindira](https://github.com/thimnahindira) com Python e openpyxl.
