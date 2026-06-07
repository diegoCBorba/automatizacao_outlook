# Automação de Envio de Relatórios por Outlook com VBA

Automação em VBA para gerar e-mails no Outlook a partir de relatórios localizados em diferentes abas do Excel. A macro lê uma tabela de configuração, captura um range específico como imagem, insere essa imagem no corpo do e-mail, preserva a assinatura automática do Outlook e abre os e-mails para revisão manual.

## Objetivo

Reduzir o trabalho repetitivo de criação de e-mails operacionais, mantendo padronização no envio de relatórios por marca, operação ou segmento.

## Funcionamento

A macro utiliza uma aba de configuração chamada `config_emails`, contendo a tabela `tb_emails`. Cada linha da tabela representa um e-mail a ser preparado.

A automação executa o seguinte fluxo:

1. Lê as configurações da tabela `tb_emails`.
2. Verifica quais linhas estão ativas.
3. Localiza a aba e o range do relatório.
4. Exporta o range como imagem `.bmp`.
5. Cria um novo e-mail no Outlook.
6. Mantém a assinatura automática do usuário.
7. Insere o texto padrão e a imagem do relatório no corpo do e-mail.
8. Abre o e-mail com `.Display` para revisão.
9. Apaga a imagem temporária gerada.

## Estrutura da Tabela

A tabela `tb_emails` deve conter as seguintes colunas:

| Coluna | Descrição |
|---|---|
| `Ativo` | Define se a linha será processada. Use `Sim` para ativar. |
| `Aba` | Nome da aba onde está o relatório. |
| `Range` | Intervalo que será capturado como imagem. Exemplo: `B2:H20`. |
| `Destinatarios` | E-mails principais, separados por `;`. |
| `CC` | E-mails em cópia. Pode ficar vazio. |
| `Assunto` | Assunto do e-mail. |

## Exemplo

| Ativo | Aba | Range | Destinatarios | CC | Assunto |
|---|---|---|---|---|---|
| Sim | Fiat | B2:H20 | email1@empresa.com;email2@empresa.com | gestor@empresa.com | Relatório Fiat |
| Sim | Jeep | B2:H20 | email1@empresa.com |  | Relatório Jeep |
| Não | Peugeot | B2:H20 | email1@empresa.com |  | Relatório Peugeot |

## Macro Principal

A macro principal é:

```vba
EnviarTodosRelatorios
````

Ela deve ser executada manualmente pelo usuário. Os e-mails são apenas abertos para revisão, não enviados automaticamente.

## Requisitos

* Microsoft Excel com suporte a VBA.
* Microsoft Outlook configurado no computador.
* Aba `config_emails` criada no arquivo.
* Tabela `tb_emails` criada com as colunas obrigatórias.
* Macros habilitadas no arquivo `.xlsm`.

## Observação Técnica

A macro mantém:

```vba
Application.ScreenUpdating = True
```

Isso é necessário porque a captura do range como imagem depende da renderização visual do Excel. Se `ScreenUpdating` for definido como `False`, a imagem pode sair em branco.

## Limpeza de Arquivos Temporários

Durante a execução, a macro gera arquivos `.bmp` temporários na pasta `%TEMP%`. Após inserir a imagem no e-mail com `SaveWithDocument:=True`, esses arquivos são apagados automaticamente.

## Segurança

A automação usa `.Display`, não `.Send`. Portanto, nenhum e-mail é enviado sem revisão e ação manual do usuário.

## Benefícios

* Reduz retrabalho operacional.
* Padroniza o envio de relatórios.
* Permite adicionar novos e-mails apenas editando a tabela.
* Preserva a assinatura automática do Outlook.
* Evita dependência de gráficos nomeados.
* Facilita a manutenção por outros auxiliares ou analistas.
