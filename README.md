# Download em lote de XMLs NFC-e (modelo 65)

Automação RPA para baixar XMLs pelo portal SVRS usando certificados digitais A1
(`.pfx`/`.p12`). O DrissionPage controla um Chrome ou Edge real, preenche a chave,
clica em **Consultar** e depois em **Exportar**.

O processo do Chrome permanece aberto (porta 9555). Cada consulta usa uma nova aba no mesmo
contexto; a aba é fechada após o download ou a falha. Uma aba-base mantém o navegador ativo.
Se solicitado, confirme o certificado na primeira consulta para reutilizar a autenticação
durante as próximas consultas do processo.
Os cookies do domínio SVRS são preservados em memória entre as consultas. O perfil contém
os dados de navegação já utilizados pela automação; não é o perfil pessoal padrão do Chrome.
A confirmação do certificado TLS depende do Windows/Chrome e pode ser solicitada novamente,
mesmo mantendo os cookies. Reiniciar o navegador não remove bloqueios por IP do portal.
A navegação acessa o site diretamente usando o certificado já instalado no Windows.
O processamento não executa cliques, teclas ou calibração na janela de autenticação.

## Interface web local

```powershell
uv sync
uv run python .\server.py
```

O navegador abrirá automaticamente. A aplicação procura uma porta livre entre `8560` e `8579`,
evitando conflito com instâncias anteriores. Selecione a planilha e os certificados, execute a
análise, informe as senhas e inicie os downloads. Ao final, use **Baixar ZIP** para salvar os XMLs.
A aplicação escuta apenas no computador local; certificados e senhas não são enviados a serviços
de terceiros nem gravados permanentemente.

## Requisitos

- Python 3.12 ou superior;
- Google Chrome ou Microsoft Edge instalado;
- certificados A1 válidos e suas senhas;
- CNPJ do emitente/participante autorizado no nome de cada certificado;
- chaves de acesso de NFC-e válidas (44 dígitos, modelo 65).

O programa identifica os certificados pelos 14 dígitos do CNPJ presentes no nome do arquivo
PFX/P12. O certificado deve pertencer ao emitente, destinatário ou participante autorizado.

## Preparação

```powershell
uv sync
```

A automação aceita diretamente uma planilha `.xlsx`. Ela percorre todas as abas e lê a coluna
`Chave fiscal`, que deve estar no cabeçalho da primeira linha:

```powershell
uv run python .\main.py --chaves ".\WIND AUSENTES FISCAL 27.10.xlsx" `
  --certificados "C:\caminho\certificados" --saida .\xml
```

Quando o CNPJ emitente da chave corresponde exatamente ao CNPJ de um certificado, esse
certificado é selecionado automaticamente. A planilha original não é modificada.

Também é possível usar um arquivo `chaves.txt` com uma chave por linha. Com vários certificados
sem correspondência pelo emitente, use `chaves.csv` e associe explicitamente cada chave ao CNPJ:

```text
chave;cnpj_certificado
43261011111111000111650010000000011234567890;27794852000154
43261022222222000122650010000000021234567890;27794852000154
```

O programa extrai sequências isoladas de 44 e 14 dígitos e ignora chaves duplicadas. O CNPJ que
faz parte da chave é o do emitente e, por isso, não é usado para escolher automaticamente o
certificado do destinatário.

Mantenha os certificados em uma pasta, por exemplo:

```text
certificados/
  EMPRESA_A_12345678000190.pfx
  EMPRESA_B_98765432000110.pfx
```

## Execução

```powershell
uv run python .\main.py --chaves .\chaves.txt --certificados "C:\caminho\certificados" --saida .\xml
```

Para processar um arquivo inteiro com um certificado específico, dispense a segunda coluna:

```powershell
uv run python .\main.py --chaves .\chaves.txt --certificados "C:\caminho\certificados" `
  --cnpj-certificado 27794852000154 --saida .\xml
```

A senha de cada certificado necessário é solicitada no terminal, sem ser exibida ou gravada.
Por segurança, o programa nunca aceita senha na linha de comando. Os XMLs são validados antes
de serem salvos e arquivos existentes não são sobrescritos por padrão.

Opções úteis:

```text
--intervalo 15      espera mínima entre consultas para reduzir bloqueios do portal
--tentativas 3      novas tentativas em erros temporários
--timeout 60        timeout de leitura do portal
--sobrescrever      substitui XMLs já existentes
```

## Segurança e limitações

- Nunca copie certificados para o repositório. As extensões estão bloqueadas no `.gitignore`.
- Planilhas fiscais `.xlsx`/`.xls` também são ignoradas para evitar versionamento de dados fiscais.
- O certificado é importado temporariamente no repositório pessoal do Windows e removido ao
  fechar o navegador. Se ele já estiver instalado com chave privada, não é alterado.
- Uma política temporária do Chrome/Edge seleciona somente o certificado correspondente para o
  domínio `dfe-portal.svrs.rs.gov.br`; o valor anterior é restaurado ao final.
- O portal somente entrega documentos autorizados para o titular do certificado.
- A automação usa o navegador real para executar o JavaScript do portal; alterações nos IDs dos
  elementos podem exigir atualização.
- Certificados A3 (token/cartão) não são suportados.
