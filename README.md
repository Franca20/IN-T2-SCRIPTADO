# Planilha Linehaul

## Abrir a planilha

Se estiver em `C:\PlanilhaAtualizada`, instale as dependencias do projeto e
execute:

```powershell
uv sync --project .\planilha_linehaul
uv run --project .\planilha_linehaul python .\planilha_linehaul\src\main.py
```

Se o terminal ja estiver em `C:\PlanilhaAtualizada\planilha_linehaul`, use:

```powershell
uv sync
uv run python src\main.py
```

O endereco da pagina de consulta deve estar na variavel `planilha_linehaul` do
arquivo `.env`. O script usa um perfil local persistente em
`%LOCALAPPDATA%\PlanilhaLinehaul\ChromeProfile-Automation-PR1-PR4`, separado de
qualquer perfil anterior. Quando o Google solicitar login, o script preenche
o e-mail, clica em "Avancar" e envia a senha do `.env`; conclua manualmente
qualquer verificacao adicional que o Google solicitar. O perfil anterior
`ChromeProfile` nao e apagado nem alterado.

O perfil contem dados privados de sessao. Nao o compartilhe nem o apague se
quiser manter o login. Em cada ciclo, o script consulta `SOC-PR1` e `SOC-PR4`
separadamente pelo input `fDestTxt`, e extrai as celulas da tabela dentro de
`.secao`. Os arquivos `dados_SOC-PR1.xlsx` e `dados_SOC-PR4.xlsx` mantem os
resultados separados, cada um com uma aba `Viagens`, resumo, cabecalhos e uma
linha por viagem. Os dados sao gravados em celulas Excel padrao, sem cores,
filtros, tabela formatada ou celulas mescladas.

## Sincronizar com a planilha compartilhada

O envio usa a API oficial do Google Sheets. Configure uma conta de servico no
Google Cloud, habilite a Google Sheets API e baixe a chave JSON. Salve o JSON
fora da pasta do projeto, por padrao em:

```text
%LOCALAPPDATA%\PlanilhaLinehaul\google-sheets-service-account.json
```

Compartilhe a planilha de destino com o e-mail da conta de servico e conceda
permissao de Editor. Nao envie nem compartilhe o arquivo JSON. Se preferir
usar outro caminho, defina `google_sheets_credentials` no `.env`; a URL pode
ser substituida com `google_sheets_destino`.

O script cria abas separadas para cada centro se necessario:
`dados_SOC-PR1`, `motoristas_finalizado`, `dados_SOC-PR4` e
`motoristas_finalizados_PR4`. A cada ciclo, substitui os dados das abas
`dados_SOC-*` e preserva o historico de finalizados, acrescentando somente LTs
ainda nao registradas, comparando pela coluna `LH Trip`. As colunas V e W dos
historicos registram `evento` (`Descarregado`) e a data/hora de deteccao
(`DD/MM/AAAA HH:MM`).

Depois de consultar PR1 e PR4 em sequencia, o script aguarda cinco minutos,
atualiza a pagina e inicia um novo ciclo. Deixe o terminal e o Chrome abertos
enquanto quiser manter a atualizacao; use `Ctrl+C` no terminal para parar.
Se uma consulta nao retornar viagens, o script preserva os arquivos e abas
anteriores daquele centro, continua o ciclo do outro e tenta novamente no
proximo intervalo de cinco minutos.

Depois de cada coleta, o script compara cada arquivo `dados_SOC-*.xlsx` com
sua copia anterior (`H-API-PR1.xlsx` ou `H-API-PR4.xlsx`). As LTs que
desapareceram sao copiadas para o historico correspondente sem duplicacao.
Depois da comparacao, o snapshot local e substituido pela coleta atual. Se
`H-API-PR4.xlsx` ainda nao existir, a primeira coleta SOC-PR4 apenas cria a
referencia; as finalizacoes do PR4 comecam a ser detectadas na rodada seguinte.
A aba Google existente `H-API-PR4` permanece inalterada.