---
name: monitor-loterias
description: Monitora os sorteios das Loterias Caixa (Mega-Sena, Lotofácil, Quina, Lotomania, Dupla Sena, Timemania, Dia de Sorte, Super Sete, Federal, Loteca), confere os resultados com fonte secundária, calcula frequências, atrasos, pares/ímpares, soma e probabilidades exatas, e gera Excel e página HTML.
---

# Monitor de Loterias Caixa

## Quando usar
Acione quando o usuário pedir: "último resultado da Mega", "atualizar loterias", "baixar histórico",
"análise da Lotofácil", "probabilidade de acertar a Quina", "gerar planilha de loterias",
"relatório das loterias", "conferir resultado", "o que saiu na Mega-Sena", "monitorar sorteios".

## Princípios
1. **A Caixa é a fonte principal.** Notícias e APIs de terceiros servem para conferência e reserva.
2. **Nunca dizer que a análise prevê sorteios.** Sorteios são independentes. Frequência e atraso
   descrevem o passado. Diga isso uma vez por resposta, sem sermão.
3. **Probabilidades são exatas** (combinatória), não estimativas.
4. **Divergência não é silenciada.** Se a Caixa e a fonte secundária discordarem, mostre os dois valores.

## Arquivos
- `loterias.py`: programa principal (coleta, conferência, análises, Excel, HTML).
- `loterias.db`: banco SQLite criado automaticamente, com o histórico.
- `saida/`: planilha `historico_loterias.xlsx` e página `analise_loterias.html`.

## Passo a passo

### 1. Preparação (uma vez)
```
pip install requests openpyxl
```
Opcional: se a Caixa exigir certificado específico, baixe `servicebus2.caixa.gov.br.cer`
do navegador e coloque na mesma pasta do `loterias.py`. O programa o detecta sozinho.

### 2. Carga inicial (retroativos)
```
python loterias.py atualizar --retro
```
Baixa todos os concursos de todas as loterias desde o concurso 1. Pode levar horas, pois
há uma pausa entre requisições para não sobrecarregar o site. Pode ser interrompido e
retomado: o programa só baixa o que falta.

### 3. Atualização a cada sorteio
```
python loterias.py atualizar
```
Baixa apenas os concursos novos. Para automatizar, agende esse comando (Agendador de Tarefas
no Windows) nos dias de sorteio, após o horário de apuração.

### 4. Conferência com fonte secundária
```
python loterias.py conferir --loteria megasena
```
Compara os últimos 20 concursos com a fonte secundária. Divergências vão para a tabela
`divergencias` e o concurso fica com status `divergente`.

### 5. Análises
```
python loterias.py analise --loteria lotofacil
python loterias.py probabilidades --loteria megasena --aposta 8
```
A análise mostra mais e menos sorteadas, atrasos, pares por sorteio, soma das dezenas e a
tabela de probabilidade de cada faixa de prêmio.

### 6. Saídas
```
python loterias.py excel    # planilha com histórico completo, uma aba por loteria
python loterias.py html     # página com gráficos, abre no navegador com duplo clique
```

## Consulta pelo chat
Quando o usuário pedir o resultado de um sorteio específico ("qual foi o resultado da Mega
de ontem"), use a busca na web, prefira o site da Caixa e informe a fonte e a data da
notícia. Não use notícia para montar histórico estatístico; isso é trabalho do programa.

## Fontes de dados
| Ordem | Fonte | Uso |
|---|---|---|
| 1 | API JSON da Caixa (`servicebus2.caixa.gov.br/portaldeloterias/api/`) | principal |
| 2 | Site de resultados ou notícia escolhido | conferência |
| 3 | API intermediária (ex.: `api.guidi.dev.br`) | reserva, marcada como `reserva` |

Quando a fonte secundária for alterada, edite apenas `FONTE_SECUNDARIA` e a função
`buscar_secundaria` em `loterias.py`.

## Limitações conhecidas
- Federal e Loteca têm formato próprio (bilhetes e jogos). O programa as coleta, mas não
  gera análise numérica para elas.
- Lotomania e Dupla Sena usam regras de bolão e de dois sorteios; as probabilidades do programa
  consideram uma aposta simples. Confira as faixas oficiais antes de usar esses números.
- Se a Caixa publicar o concurso sem as dezenas, o programa não salva e tenta de novo depois.
- Os campos da API da Caixa podem mudar. Se a coleta falhar em todas as loterias, confira
  primeiro a estrutura do JSON (`listaDezenas`, `numero`, `dataApuracao`) em `buscar_caixa`.

## Teste de primeira execução
1. `python loterias.py atualizar --loteria megasena` deve mostrar o último concurso e baixar alguns.
2. `python loterias.py probabilidades --loteria megasena` deve mostrar a faixa da sena como
   "1 em 50,063,860".
3. Se o passo 1 falhar, copie a mensagem de erro e envie para revisão.
