# Outlook Exporter

Aplicação desktop em Python 3.12 para Windows que exporta e-mails do Outlook / Microsoft 365 usando exclusivamente a Microsoft Graph API com autenticação OAuth2 via MSAL.

## O que a aplicação faz

- Autentica com conta Microsoft sem client secret.
- Reutiliza cache local de autenticação entre execuções.
- Percorre a caixa de e-mail do usuário autenticado via Microsoft Graph.
- Navega recursivamente por pastas e subpastas ilimitadas.
- Segue a paginação `@odata.nextLink` até o fim.
- Exporta e-mails para Excel em lotes.
- Baixa anexos para `output/anexos`.
- Registra progresso e erros em `output/log.txt`.

## Requisitos

- Python 3.12
- Uma app registrada no Azure Entra ID
- Permissão delegada `Mail.Read`
- Aplicação do tipo Desktop / Public Client

## Registrar a aplicação no Azure

1. Acesse o portal do Azure / Microsoft Entra Admin Center.
2. Crie um novo registro de aplicativo.
3. Defina um nome para a aplicação.
4. Em Supported account types, escolha a opção adequada para sua organização.
5. Em Redirect URI, selecione Public client / Mobile and desktop e use `http://localhost`.
6. Após criar o app, copie o `Application (client) ID` e o `Directory (tenant) ID`.
7. Em API permissions, adicione Microsoft Graph -> Delegated permissions -> `Mail.Read`.
8. Conceda consentimento se necessário pela política da sua organização.
9. Em Authentication, habilite public client flows, se o portal solicitar essa opção.

## Como preencher o `.env`

Crie um arquivo `.env` na raiz do projeto baseado em `.env.example`.

```env
CLIENT_ID=seu-client-id-aqui
TENANT_ID=seu-tenant-id-aqui
```

Não use client secret.

## Instalação

```powershell
py -3.12 -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

## Execução

```powershell
python app.py
```

Na primeira execução, a janela de login Microsoft será aberta automaticamente. Depois disso, o cache local será reutilizado.

## Filtros

A aplicação aceita os parâmetros:

- `--start-date YYYY-MM-DD` ou ISO 8601
- `--end-date YYYY-MM-DD` ou ISO 8601
- `--mode all`
- `--mode inbox`
- `--mode sent`

Exemplo:

```powershell
python app.py --mode inbox --start-date 2025-01-01 --end-date 2025-12-31
```

## Saída gerada

- Excel final: `output/emails.xlsx`
- Anexos: `output/anexos/<ID-da-mensagem>/`
- Cache de autenticação: `output/msal_cache.bin`
- Log: `output/log.txt`

## Excel

O arquivo Excel contém uma linha por e-mail com as colunas pedidas, incluindo remetente, destinatários, datas, corpo, flag, anexos e caminhos completos dos arquivos baixados.

## Anexos

Todos os anexos acessíveis pela Graph são salvos em uma subpasta por mensagem. Quando a Graph não entrega bytes diretos para um tipo específico de anexo, a aplicação salva o conteúdo de fallback com metadados para não perder a referência do item.

## Observações importantes

- A aplicação usa permissões delegadas. Ela exporta a caixa do usuário autenticado e as pastas que essa identidade consegue acessar pela Graph.
- Para cenários com várias caixas compartilhadas ou acesso tenant-wide, seriam necessárias permissões adicionais que não foram incluídas neste projeto por exigência do requisito.
- O exportador foi desenhado para processar caixas grandes com paginação e escrita em lote, evitando manter todo o conteúdo em memória ao mesmo tempo.
