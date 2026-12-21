# Privacidade

> **English:** MailSize has no network code, no telemetry and no servers. It reads your mailbox through classic Outlook's MAPI (Outlook's own connection to your Exchange server) and writes only to the backup folder you choose and `%APPDATA%\MailSize\settings.json`.

## Para onde vão os seus dados

| Dado | Origem | Destino | Sai do PC? |
|---|---|---|---|
| Emails, pastas, tamanhos e datas | Seu servidor Exchange, **pelo Outlook** (MAPI) | Memória do MailSize, só enquanto ele está aberto | Não |
| Backup (`.msg`, `.html`, índice, CSV) | Gerado pelo MailSize | A pasta que **você** escolhe; o padrão é o OneDrive da organização | Pelo cliente do OneDrive, quando a pasta é sincronizada (o padrão). O MailSize não envia nada |
| Configurações (pasta de destino, domínios internos, nº de cópias) | Você | `%APPDATA%\MailSize\settings.json` | Não |
| Telemetria, estatísticas de uso, relatórios de erro | Não existem | Nenhum | Não |

## O que o MailSize **não** faz

- **Rede.** Não abre conexões de rede e não usa nenhuma biblioteca de rede. A comunicação com o Exchange é feita pelo Outlook, com a sua conta e as mesmas permissões que você já tem no Outlook.
  Exceção visível: na janela de ajuda "Outlook clássico não encontrado", dois botões abrem páginas oficiais da Microsoft (instalar o Outlook clássico / o Microsoft 365) **no seu navegador e só quando você clica**. Quem acessa o site é o navegador; o MailSize só passa o endereço para o Windows.
- **Credenciais.** Não pede, não guarda e não lê senhas: usa o perfil do Outlook já aberto no Windows.
- **Outros programas.** Não instala serviços, não cria tarefas agendadas, não roda em segundo plano depois de fechado e não muda o registro (só lê, para saber se o Outlook clássico está instalado).
- **Conteúdo remoto.** O índice (`index.html`) e as visualizações dos emails não carregam nada da internet. A visualização bloqueia scripts e conteúdo remoto com Content-Security-Policy e iframe em sandbox, então pixels de rastreamento em emails antigos não são acionados.
- **Sem o seu comando.** Não apaga nada sem você escolher as pastas, confirmar e digitar `APAGAR`.

## O que ele altera na sua caixa de correio

Só em **Backup e apagar**, e só nas pastas que você marcou:

- **☑ backup:** apaga cada email **depois** que o backup `.msg` foi gravado e verificado.
- **✖ só apagar:** apaga sem backup.

A exclusão usa o mesmo mecanismo do Shift+Delete do Outlook: o email vai para os Itens Recuperáveis do Exchange e é eliminado depois do prazo de retenção da sua organização.

## Onde ficam as cópias

O backup contém **o conteúdo completo dos emails e anexos**. Trate a pasta de backup como trataria a própria caixa de correio:

- O padrão é o OneDrive da organização: o backup fica na nuvem do próprio tenant, onde o IATec (administrador do OneDrive/SharePoint) consegue resgatá-lo.
- Uma pasta sincronizada (OneDrive, SharePoint, rede) envia os emails para esse serviço. Isso é feito por esse serviço, não pelo MailSize.
- Evite serviços fora da organização (Google Drive, OneDrive pessoal): os emails sairiam do tenant.
- Se o backup sair do seu controle, use BitLocker ou outro mecanismo de criptografia de disco.

## Como verificar

- O código está todo neste repositório.
- Para conferir a ausência de rede, procure por `socket`, `http`, `urllib` e `requests` em `mailsize/`: não há nenhum.
- Cada Release é compilada pelo GitHub Actions a partir do código desta versão (veja `.github/workflows/release.yml`) e traz o SHA-256 de cada zip.
