# Segurança

> **English:** Please don't open a public issue for security problems. Report them privately: [Security → Report a vulnerability](https://github.com/7oolguy/MailSize/security/advisories/new). Only the latest release is supported.

## Como reportar

Não abra uma *issue* pública para problemas de segurança. Reporte em particular pelo GitHub: **[Security → Report a vulnerability](https://github.com/7oolguy/MailSize/security/advisories/new)**.

Só a versão mais recente recebe correções. A primeira resposta deve vir em até uma semana.

## Modelo de ameaças

O MailSize roda com **as permissões do usuário logado** e acessa **apenas as caixas que o Outlook dele já abre**. Ele não eleva privilégios e não precisa de administrador.

| Área | Risco | Mitigação |
|---|---|---|
| **Apagar emails** | Perder emails sem backup | Exclusão só depois de gravar e **reabrir** o `.msg` (assunto e anexos conferidos); pasta por pasta; dupla confirmação (Sim/Não + digitar `APAGAR`); resumo por caixa de correio; pastas do sistema e Itens Recuperáveis travadas; para após 25 erros seguidos |
| **Conteúdo de emails no índice** | Scripts ou rastreadores em emails antigos | A visualização tem Content-Security-Policy `default-src 'none'` (sem scripts e sem rede) e fica num iframe com `sandbox` sem `allow-scripts`; todo texto é escapado antes de virar HTML |
| **Nomes de arquivo** | Assuntos com caracteres inválidos, nomes reservados (`CON`, `NUL`…), caminhos longos | Nomes saneados, limite de caminho, sufixo `(2)` em colisões, arquivo final só aparece depois de verificado (`.part` → renomeado) |
| **Cadeia de build** | Dependência maliciosa ou alterada | Versões fixas (`requirements-build.txt`), build no GitHub Actions a partir do código da tag, SHA-256 publicado com cada zip, lançador do PyInstaller compilado na build |
| **Antivírus** | Falso positivo bloqueia o app | Distribuição em pasta (sem descompactar no `%TEMP%`) e informações de versão no executável. Não peça a ninguém para desativar o antivírus |
| **Bits do Office** | MAPI de outra arquitetura | `mailsize/environment.py` detecta a diferença e desativa backup e apagar com uma explicação, em vez de falhar no meio |

## Fora do escopo

- Proteção dos backups depois de gravados: a pasta é de quem escolheu. Use criptografia de disco se ela sair do seu controle.
- Políticas de retenção e Itens Recuperáveis do Exchange, que são definidos pela organização.
