# Lotofácil e Mega-Sena

Controle automático de quatro jogos por modalidade, com conferência e reposição.

## Como usar

Instale o [Python 3.10+](https://www.python.org/downloads/) e marque a opção Add Python to PATH. Abra o terminal na pasta do projeto:

```bash
python -m pip install -r requirements.txt
```

Atualize a planilha de resultados com o histórico completo da Caixa, feche o Excel e execute:

| Lotofácil | Mega-Sena |
| --- | --- |
| `python controle.py` | `python mega_sena.py` |
| 15 dezenas de 01 a 25 | 6 dezenas de 01 a 60 |
| Descarte: 10+ acertos | Descarte: 4+ acertos |
| Filtro histórico: até 12 acertos | Filtro histórico: até 3 acertos |

## Arquivos

| Arquivo | Função |
| --- | --- |
| `controle.py` | Executa a Lotofácil |
| `mega_sena.py` | Executa a Mega-Sena |
| `Lotofácil.xlsx` | Resultados oficiais |
| `Mega-Sena.xlsx` | Resultados oficiais |
| `Controle_Jogos.xlsx` | Jogos e histórico da Lotofácil |
| `Controle_Mega_Sena.xlsx` | Jogos e histórico da Mega-Sena |
| `Analise.ipynb` | Execução via Jupyter |
| `sorteio_exemplo.py` | Exemplo de sorteio |
| `requirements.txt` | Dependências |
| `test_controle.py` | Testes automatizados |
| `.gitignore` | Arquivos ignorados pelo Git |
| `.gitattributes` | Configurações do Git |
| `LICENSE` | Licença |
| `README.md` | Instruções |

**Importante:** não edite nem exclua as planilhas de controle. Os backups são automáticos e locais; preserve o controle atualizado no GitHub.

Os filtros históricos não aumentam a probabilidade de ganhar.
