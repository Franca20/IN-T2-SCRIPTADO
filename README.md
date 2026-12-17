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

O endereco da planilha deve estar na variavel `planilha_linehaul` do arquivo
`.env`. O script usa um perfil local persistente em
`%LOCALAPPDATA%\PlanilhaLinehaul\ChromeProfile-Automation`, separado de
qualquer perfil anterior. Quando o Google solicitar login, o script preenche
o e-mail, clica em "Avancar" e envia a senha do `.env`; conclua manualmente
qualquer verificacao adicional que o Google solicitar. O perfil anterior
`ChromeProfile` nao e apagado nem alterado.

O perfil contem dados privados de sessao. Nao o compartilhe nem o apague se
quiser manter o login. Depois de carregar a pagina, o script digita `SOC-PR1`
no input `fDestTxt`, pressiona Enter e extrai as celulas da tabela dentro de
`.secao`. O arquivo `dados_SOC-PR1.xlsx` tem uma aba `Viagens`, com o resumo,
cabecalhos e uma linha por viagem. Os dados sao gravados em celulas Excel
padrao, sem cores, filtros, tabela formatada ou celulas mescladas.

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

O script cria as abas `dados_SOC-PR1` e `motoristas_finalizado` se necessario.
A cada coleta, substitui os dados da primeira aba pelos dados atuais. Na aba de
finalizados, preserva o historico e acrescenta somente LTs ainda nao
registradas, comparando pela coluna `LH Trip`.

Depois de cada coleta, o script aguarda cinco minutos, atualiza a pagina e
substitui o mesmo arquivo Excel com os dados mais recentes, em loop continuo.
Deixe o terminal e o Chrome abertos enquanto quiser manter a atualizacao; use
`Ctrl+C` no terminal para parar.

Depois de cada coleta, o script compara `dados_SOC-PR1.xlsx` com a copia da
coleta anterior em `H-API-PR1.xlsx`. As LTs que desapareceram sao copiadas
para `motoristas_finalizado.xlsx` sem duplicacao. Somente depois da comparacao,
`H-API-PR1.xlsx` e substituido pela coleta atual para servir de referencia na
proxima rodada. Assim, motoristas que surgirem em rodadas futuras tambem
poderao ser arquivados quando desaparecerem.