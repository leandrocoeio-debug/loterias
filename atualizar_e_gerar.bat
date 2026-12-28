@echo off
cd /d C:\loterias
echo Atualizando os sorteios novos...
for %%L in (megasena lotofacil quina) do python loterias.py atualizar --loteria %%L
echo.
echo Gerando a pagina de analise...
python loterias.py html
echo.
pause
