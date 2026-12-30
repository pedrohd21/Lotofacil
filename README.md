# Lotofácil

Controle local de quatro combinações de 15 dezenas. Regras fixas: descarte após o primeiro concurso com 10 ou mais pontos, reposição até quatro jogos ativos e filtro de geração de no máximo 12 pontos em qualquer concurso do histórico oficial disponível. As combinações já registradas nunca são reutilizadas.

## Executar no VS Code

1. Abra a pasta do projeto e instale Python 3.10+ e as extensões Python e Jupyter.
2. No terminal, execute `python -m pip install -r requirements.txt`.
3. Substitua **somente** o arquivo `Lotofácil.xlsx` pelo histórico completo da Caixa.
4. Feche o Excel, abra `Analise.ipynb`, selecione o kernel e clique em **Run All**. Também é possível executar `python controle.py` na pasta do projeto.

O arquivo `Controle_Jogos.xlsx` é a memória do sistema. Não edite suas células nem exclua o arquivo. Faça commit e push do controle atualizado para preservar também a versão mais recente no GitHub.

## Atualização e migração

- As duas abas existentes (Jogos ativos e Jogos descartados) permanecem no formato original. A terceira, Histórico de resultados, é criada automaticamente na primeira execução desta versão. Registra o ID, o concurso, sua data e a pontuação calculada de cada jogo durante seu período ativo, inclusive concursos em que foi mantido.
- A migração reconstrói as pontuações desde o primeiro concurso após a criação de cada jogo até o descarte ou último concurso conferido, usando o histórico oficial disponível. Resultados de jogos gerados após um lote não são inventados retroativamente. A planilha não comprova que uma aposta tenha sido efetivamente realizada.
- Quando vários concursos são baixados juntos, somente os jogos existentes são conferidos; a reposição ocorre após o último concurso disponível. Reexecutar sem resultados novos não reescreve o arquivo depois de migrado.
- A partir da migração, uma assinatura SHA-256 detecta mudanças nas dezenas ou datas de concursos já processados. Se houver divergência, a execução é interrompida para conferência. A primeira migração não pode detectar alterações históricas anteriores para as quais não exista registro.
- Cada atualização valida o Excel temporário, cria um backup exato do controle anterior em `backups/` e só então substitui o arquivo. Os backups são locais, sem exclusão automática. Não substituem os commits no GitHub.
- Se o controle sumir e existirem backups, a execução é bloqueada. Restaure o controle mais recente disponível (do GitHub ou de um backup) antes de continuar. Um backup anterior à última atualização não contém os jogos gerados naquela atualização.
- Uma execução simultânea é bloqueada por `.controle.lock`. Se o processo for encerrado à força, remova esse arquivo apenas depois de confirmar que não há outra execução em andamento.
- Em caso de falha, confira o erro. O controle anterior permanece salvo. O filtro pode se tornar tão restritivo que não seja possível encontrar quatro combinações dentro do limite de tentativas; nesse caso o programa interrompe sem reescrever o controle.

## Testes

`python -m unittest -v`

Utilizam planilhas temporárias e sorteios simulados, sem alterar o controle real.

## Mega-Sena

Para usar a versao da Mega-Sena, coloque o historico completo da Caixa em `Mega-Sena.xlsx` e execute `python mega_sena.py`.

O arquivo precisa ter as colunas `Concurso`, `Data do Sorteio` e seis colunas de dezenas, como `Bola 01` ate `Bola 06`. A versao cria `Controle_Mega_Sena.xlsx` e usa a pasta `backups_mega_sena`.

Ela mantem quatro jogos de seis dezenas entre 01 e 60. Um jogo e descartado ao fazer quadra ou melhor (4, 5 ou 6 acertos), e a reposicao rejeita combinacoes repetidas ou que ja tenham feito quadra no historico. Esse filtro nao aumenta a probabilidade de ganhar; serve apenas para organizacao e acompanhamento.

## Probabilidade

O filtro histórico e o descarte após 10 acertos não oferecem vantagem matemática em sorteios independentes. Este é um projeto de organização e acompanhamento de resultados.
