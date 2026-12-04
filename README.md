# Download em lote de XMLs NFC-e (modelo 65)

Automação RPA para baixar XMLs de NFC-e pelo portal SVRS usando o certificado digital A1 já
instalado no Windows. O DrissionPage controla um Chrome ou Edge real, preenche a chave, clica em
**Consultar** e depois em **Exportar**. Cada XML é validado (estrutura e chave) antes de ser salvo.

## Requisitos

- Windows com Python 3.12 ou superior e [uv](https://docs.astral.sh/uv/);
- Chromium, Google Chrome ou Microsoft Edge instalado;
- certificado A1 instalado no repositório pessoal do Windows (`Cert:\CurrentUser\My`), com chave
  privada, pertencente ao emitente, destinatário ou participante autorizado das notas;
- chaves de acesso de NFC-e válidas (44 dígitos, modelo 65).

Certificados A3 (token/cartão) não foram testados.

## Interface web local

```powershell
uv sync
uv run python .\server.py
```

O navegador abre automaticamente. A aplicação procura uma porta livre entre `8560` e `8579` e
escuta apenas em `127.0.0.1`. Selecione a planilha, clique em **Analisar planilha**, ajuste o
intervalo e as tentativas e clique em **Iniciar downloads**. Ao final, use **Baixar ZIP**.

Se o Chromium estiver instalado em um caminho não usual, configure `NFE_BROWSER_PATH` com o
caminho completo do executável antes de iniciar o servidor.

No Webtop (Linux), o caminho `/usr/bin/chromium` é detectado automaticamente. Reinicie o servidor
após atualizar o código no Webtop.

O certificado precisa estar disponível ao Chromium dentro do Webtop; o repositório de
certificados do Windows não é compartilhado com o contêiner.
Para confirmar o seletor do certificado no Webtop, instale `xdotool`, `python3-gi` e a biblioteca
GI do AT-SPI no sistema. O monitor só envia `Tab` três vezes e `Enter` quando identifica o
diálogo de certificado do portal SVRS no processo Chromium e encontra uma única opção.

Somente um processamento é executado por vez. Processamentos finalizados são descartados ao
analisar uma nova planilha ou após 1 hora sem uso.

## Linha de comando

```powershell
uv run python .\main.py --chaves ".\WIND AUSENTES FISCAL 27.10.xlsx" --saida .\xml
```

Opções:

```text
--saida PASTA            pasta onde os XMLs são salvos (padrão: xml)
--intervalo 15           segundos entre consultas, mínimo 5, para reduzir bloqueios do portal
--tentativas 3           tentativas por chave em erros temporários
--timeout 60             timeout das operações no portal, em segundos
--sobrescrever           substitui XMLs já existentes (por padrão eles são mantidos)
--reiniciar-navegador    fecha e reabre o navegador a cada consulta
```

O código de saída é `0` quando todas as chaves foram concluídas e `1` quando houve falha.

## Arquivo de chaves

- **XLSX:** todas as abas são lidas; a coluna `Chave fiscal` deve estar no cabeçalho da primeira
  linha (maiúsculas e acentos são ignorados).
- **TXT/CSV:** qualquer sequência isolada de 44 dígitos é tratada como chave; as demais colunas
  são ignoradas.

Chaves duplicadas são ignoradas e chaves inválidas (tamanho, modelo ou dígito verificador) são
listadas como erro sem interromper o lote. A planilha original não é modificada.

## Funcionamento do navegador

- O navegador usa um perfil próprio da automação (não o perfil pessoal) e permanece aberto na
  porta `9555` entre execuções, para reaproveitar a autenticação com o certificado.
- Cada consulta usa uma nova aba, fechada após o download ou a falha.
- No Windows, confirme o certificado manualmente quando solicitado. No Webtop, o monitor tenta
  confirmá-lo automaticamente; quando houver mais de uma opção, faça a seleção manualmente.
- Se o portal responder "IP não autorizado devido múltiplas consultas", o lote é interrompido para
  não prolongar o bloqueio. Reiniciar o navegador não remove esse bloqueio.

## Testes

```powershell
uv run python -m unittest discover -s tests
```

## Segurança e limitações

- Nunca copie certificados para o repositório; `.pfx`, `.p12` e `.pem` estão no `.gitignore`.
- Planilhas (`.xlsx`/`.xls`), listas de chaves e a pasta `xml/` também são ignoradas, para evitar
  versionar dados fiscais.
- Os arquivos enviados à interface web ficam em pastas temporárias e são apagados ao descartar o
  processamento ou encerrar o servidor.
- O portal só entrega documentos autorizados para o titular do certificado.
- Mudanças nos elementos da página do portal (`#ChaveAcessoDfe`, botão **Consultar**,
  `#btnExportar`) podem exigir atualização da automação.
