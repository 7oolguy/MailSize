# MailSize

> **English summary.** MailSize is a Windows app for **classic Outlook** that shows how much mail each mailbox holds per year and folder, backs selected mail up as verified `.msg` files with an offline, searchable `index.html`, and deletes from the server only what was backed up and verified. It runs entirely on your PC: no telemetry, no servers of its own, and nothing uploaded anywhere. Its only connection is the one Outlook already has to your Exchange / Microsoft 365 mailbox. The UI is in Brazilian Portuguese. Download it from [Releases](https://github.com/7oolguy/MailSize/releases) (x64 or x86, matching your Office). See [PRIVACY.md](PRIVACY.md) and [SECURITY.md](SECURITY.md).

---

O MailSize mostra **quanto espaço os emails ocupam, por caixa, ano e pasta**, faz **backup** deles em arquivos `.msg` verificados, com um **índice para pesquisar offline**, e **apaga da caixa** só o que já foi salvo e conferido. Ele serve para liberar espaço da caixa do Exchange / Microsoft 365 sem perder nada.

- Roda **no seu computador**, com o **Outlook clássico** que você já usa.
- Não envia nada para lugar nenhum, não tem servidor próprio e não coleta dados de uso.
- Código aberto (MIT). Cada versão é compilada pelo GitHub a partir deste código.

## Sumário

1. [Requisitos](#requisitos)
2. [Qual versão baixar: x64 ou x86](#qual-versão-baixar-x64-ou-x86)
3. [Instalar](#instalar)
4. [Usar](#usar)
5. [O backup](#o-backup)
6. [O que acontece ao apagar](#o-que-acontece-ao-apagar)
7. [Restaurar emails do backup](#restaurar-emails-do-backup)
8. [Privacidade e segurança](#privacidade-e-segurança)
9. [Antivírus](#antivírus)
10. [Limites conhecidos](#limites-conhecidos)
11. [Compilar e publicar](#compilar-e-publicar)
12. [Como funciona por dentro](#como-funciona-por-dentro)

## Requisitos

| Requisito | Detalhe |
|---|---|
| Windows 10 ou 11 | 64 ou 32 bits |
| **Outlook clássico** | Microsoft 365 Apps ou Office 2016 e mais novos. O **"novo Outlook"** não serve: ele não tem a interface MAPI que o MailSize usa. |
| Conta Exchange / Microsoft 365 | Configurada no Outlook, com o perfil já aberto pelo menos uma vez |
| Espaço em disco | Para o backup: cerca de 1,2× o tamanho do que você selecionar |

Ao abrir, o MailSize verifica esses pontos e avisa se algo estiver faltando.

**Sem Outlook clássico?** O MailSize abre uma janela de ajuda com dois caminhos:
1. **Procurar o "Outlook (classic)"** no menu Iniciar, ou desligar o botão "Novo Outlook". Muitos PCs têm os dois.
2. **Instalar o Outlook clássico**, com links para as páginas oficiais da Microsoft. Precisa de licença com apps de desktop (E3/E5, Business Standard/Premium, Apps for business/enterprise; E1, Business Basic e F1/F3 não incluem) e de administrador do PC.

Sem licença ou sem administrador no PC, a TI pode rodar o MailSize num PC dela com **acesso total temporário** à caixa (Exchange admin center › Caixas de correio › Delegação, ou `Add-MailboxPermission` / `Remove-MailboxPermission`). A caixa aparece como um ramo próprio na tabela.

Quando alguém roda o MailSize numa caixa que não é a dele (caixa compartilhada, ou a TI com acesso total), a confirmação de apagar destaca essas caixas e pede para confirmar com o dono.

## Qual versão baixar: x64 ou x86

O MailSize lê os emails pela mesma interface (MAPI) que o Outlook usa por dentro, e para isso **precisa ter os mesmos bits do Office**:

1. Abra o Outlook › **Arquivo** › **Conta do Office** › **Sobre o Outlook**.
2. Na primeira linha aparece **64 bits** ou **32 bits**.
3. Baixe `MailSize-<versão>-windows-x64.zip` para 64 bits, ou `MailSize-<versão>-windows-x86.zip` para 32 bits.

Com a versão errada, o MailSize abre e mostra os totais da cópia local, mas **backup e apagar ficam desativados**, e ele explica o motivo.

## Instalar

1. Baixe o zip em **[Releases](https://github.com/7oolguy/MailSize/releases)** ou pelo site DoneForYou.
2. Opcional: confira a integridade. O SHA-256 de cada zip está na Release, e no PowerShell você roda:
   ```powershell
   Get-FileHash .\MailSize-0.2.0-windows-x64.zip -Algorithm SHA256
   ```
3. Extraia a **pasta inteira** para um lugar no disco local, por exemplo `C:\Ferramentas\MailSize\`.
   - O `MailSize.exe` **não funciona sozinho**: ele precisa da subpasta `_internal` ao lado.
   - Evite Documentos ou Área de Trabalho se eles estiverem no OneDrive: os quase mil arquivos seriam sincronizados para a nuvem.
4. Abra `MailSize.exe`. Não precisa instalar nada nem ser administrador.

## Usar

1. **Analisar Outlook.** O MailSize lê do **servidor** todas as caixas do seu perfil (a sua, compartilhadas, Arquivo Online) e monta a tabela **Caixa › Ano › Pasta**, com número de emails, tamanho e %. Leva poucos segundos.
2. **Escolha o que fazer.** Clique numa caixa, num ano ou numa pasta para trocar a ação. O clique direito escolhe a ação direto.

   | Ação | O que faz |
   |---|---|
   | ☑ **backup** | Salva cada email em `.msg`. Em "Backup e apagar", apaga da caixa depois que o arquivo foi verificado. |
   | ✖ **só apagar** | Apaga **sem salvar**, para spam, temporários e lixo. Só roda em "Backup e apagar". |
   | ☐ **ignorar** | Não toca. É o padrão. |

   Clicar numa caixa ou num ano aplica a ação a todas as pastas dentro dele; um nível com ações diferentes aparece como `◐ misto`. Pastas do sistema e os **Itens Recuperáveis** do servidor aparecem com o tamanho, mas ficam **travadas (só leitura)**.
3. **Salvar backup em:** escolha a pasta, que pode ser outro HD, um pendrive ou uma pasta de rede. O espaço livre aparece ao lado.
4. **Backup…** só salva. **Backup e apagar…** salva e depois apaga.
   - A confirmação mostra quantos emails e quanto espaço, separado por caixa, e pede que você digite `APAGAR`.
   - O que for apagar **sem** backup aparece numa linha própria.
5. **Acompanhe:** fase, pasta atual, emails e MB, velocidade, tempo restante, erros. **Parar** interrompe depois do email atual, e o que já foi salvo e verificado continua valendo.
6. No fim, use **Abrir índice**, **Abrir pasta do backup** ou **Abrir log (CSV)**.

**Cópias em paralelo:** o padrão é 8. Um backup roda a cerca de 5 MB/s (uns 20 GB por hora). Esse limite é do Exchange Online, por caixa, e não do PC: com 16 cópias ficou mais lento.

**Domínios internos:** define o que conta como "Interno" na categorização. Vem preenchido com o domínio da sua conta; separe outros domínios por vírgula.

## O backup

```
<pasta escolhida>\
  MailSize-20261217-143644.csv          ← log da execução: cada email, salvo/erro, apagado sim/não
  usuario@empresa.com\                  ← uma pasta por caixa de correio
    index.html                          ← abra no navegador: pesquisa tipo cliente de email, offline
    MailSize-index.jsonl                ← dados do índice
    MailSize-search\2024.js …           ← texto dos emails para a pesquisa no corpo
    2024\
      Internos\ Externos\ Newsletters e automáticos\ Reuniões\ Calendário, contatos e tarefas\
        Caixa de Entrada\
          2024-03-05 1412 - Assunto.msg  ← o email completo, com anexos (abre no Outlook)
          2024-03-05 1412 - Assunto.html ← visualização usada pelo índice
```

- **`.msg`** é o formato nativo do Outlook: dá dois cliques e ele abre com remetente, destinatários, corpo e **todos os anexos**.
- **Categorias:** são regras simples, sem IA:
  - **Reuniões:** convites.
  - **Newsletters e automáticos:** cabeçalhos de lista, `noreply@` e similares.
  - **Internos e Externos:** decidido pelo domínio.
  - **Calendário, contatos e tarefas.**

  Anexos e emails "Grandes" (≥ 10 MB) viram etiquetas pesquisáveis.
- **`index.html`**:
  - Árvore Ano › Categoria › Pasta, lista de emails e painel de leitura.
  - Pesquisa sem acento em remetente, destinatários, assunto, nomes de anexos e corpo.
  - Operadores: `de:` `para:` `cc:` `assunto:` `corpo:` `anexo:` `pasta:` `categoria:` `tem:anexo` `esta:apagado` `depois:2024-03-01` `antes:` `tamanho>5mb` `"frase exata"` `-excluir`.
  - Funciona offline: dois cliques no arquivo bastam.
- **Rodar de novo na mesma pasta** não duplica nada: o que já está no backup e ainda abre corretamente é reaproveitado.

> As pastas de categoria ficam com nomes fixos em inglês no disco (`Internal`, `External`, `Newsletters & automated`, `Meetings`, `Calendar, contacts & tasks`) para que backups de versões diferentes caiam no mesmo lugar. O app e o índice mostram os nomes em português.

## O que acontece ao apagar

- Cada email só é apagado **depois** que o `.msg` dele foi gravado, reaberto e conferido (assunto e anexos batem com o original). Se o backup de um email falha, **esse email não é apagado**.
- A exclusão é feita **pasta por pasta**, logo depois do backup daquela pasta. Se você parar ou o PC desligar no meio, todo email já apagado tem o backup verificado no disco.
- A exclusão é **definitiva para o Outlook**: o email não passa pela lixeira. O Exchange o mantém em **Itens Recuperáveis** pelo prazo de retenção da organização (14 dias por padrão; políticas de retenção ou retenção legal podem segurar por mais tempo) e depois o elimina. O espaço da caixa é liberado nesse processo.
- **Só apagar** (✖) não tem backup: o email não pode ser restaurado pelo MailSize.
- Com backup, o email pode voltar para a caixa: veja [Restaurar emails do backup](#restaurar-emails-do-backup).
- Apagar itens do **Calendário** tira os compromissos da agenda, inclusive séries recorrentes criadas naquele ano; a confirmação avisa quando há pastas assim marcadas.

## Restaurar emails do backup

O botão **Restaurar…** devolve à caixa de correio emails que o MailSize apagou depois do backup. Não precisa analisar o Outlook antes.

1. Clique em **Restaurar…** e escolha a pasta do backup: a da caixa (a que tem `index.html` e as pastas dos anos) ou a pasta acima dela.
2. A janela lista, por caixa, as pastas com emails apagados que ainda não voltaram. Clique nas pastas que devem voltar (clicar na caixa marca todas).
3. Confirme. Cada email volta para **a pasta de onde saiu**, que é recriada se não existir mais. Para revisar antes, marque **Colocar tudo numa pasta separada** e eles vão para `Restaurados pelo MailSize`, com as mesmas subpastas.

- O email volta como era: datas de recebimento e envio, remetente, destinatários, anexos e lido/não lido. Não vira rascunho.
- O Outlook precisa ter a caixa de destino no perfil (a mesma caixa de onde o email saiu).
- Os arquivos do backup não mudam. O índice marca cada email restaurado, então rodar de novo **não duplica**.
- Os emails restaurados voltam a ocupar espaço na caixa.
- Um log `MailSize-restauracao-<data>.csv` fica na pasta do backup, com cada email restaurado ou com erro.

Sem a janela: `MailSize.exe --restore <pasta do backup> "Caixa de Entrada|Pasta/Subpasta" resultado.json` (`*` restaura todas as pastas).

## Privacidade e segurança

Resumo. Os detalhes estão em [PRIVACY.md](PRIVACY.md) e [SECURITY.md](SECURITY.md).

- **Nenhum dado sai do seu PC pelo MailSize.**
  - O programa não tem código de rede: não usa `socket`, `http` nem `urllib`, e não acessa nenhum site.
  - A única comunicação é a do próprio Outlook (MAPI) com o seu servidor Exchange, a mesma que o Outlook já faz para mostrar seus emails.
- **Sem telemetria**, sem conta, sem login próprio. Ele usa o perfil do Outlook que já está aberto no Windows.
- **Grava apenas:**
  - a pasta de backup que você escolher;
  - `%APPDATA%\MailSize\settings.json`, com a pasta de destino, os domínios internos e o número de cópias.
- **O índice e as visualizações** são arquivos locais. A visualização de cada email bloqueia scripts e conteúdo remoto (Content-Security-Policy + iframe em sandbox): abrir um email antigo não executa código nem carrega pixels de rastreamento.
- **Cuidado com onde salva:** se a pasta de backup estiver no OneDrive/SharePoint, os emails vão para a nuvem pelo OneDrive, não pelo MailSize. Use um disco local ou externo se a ideia é liberar espaço da nuvem.
- **Build verificável:**
  - Cada versão é compilada pelo GitHub Actions a partir deste código, com dependências em versões fixas (`requirements-build.txt`).
  - A Release traz o SHA-256 de cada zip.

## Antivírus

Programas Python empacotados às vezes são marcados por engano pelos modelos de *machine learning* dos antivírus (por exemplo `Trojan:Win32/Bearfoos.A!ml`). O MailSize reduz isso:

- é distribuído como **pasta**, não como um `.exe` único que se descompacta no `%TEMP%`;
- tem o **lançador do PyInstaller compilado na própria build**;
- traz **informações de versão** no executável.

Se mesmo assim o antivírus bloquear:
- informe o falso positivo à Microsoft em <https://aka.ms/wdsi>;
- na sua organização, peça à TI um *indicator* de "Allow" no Microsoft Defender for Endpoint.

**Não desative o antivírus.** A solução definitiva é assinar o executável com um certificado de assinatura de código.

## Limites conhecidos

- **Só Outlook clássico no Windows.** O novo Outlook, o Outlook na web e o Outlook para Mac não têm MAPI.
- **Velocidade:** cerca de 20 GB por hora por caixa, limite do Exchange Online.
- **Itens Recuperáveis** (inclusive o que o próprio MailSize apagou) só são esvaziados pelo Exchange ou por um administrador.
- **Liberar espaço da caixa** não libera, em geral, o armazenamento do SharePoint/OneDrive do tenant, que é separado. Em tenants Education com armazenamento em *pool*, as caixas (exceto o Arquivo Online) contam no pool.
- **Executável não assinado:** o Windows pode mostrar o SmartScreen em arquivos baixados da internet (Mais informações › Executar assim mesmo).

## Compilar e publicar

**Rodar do código** (Windows, Python 3.10+ dos mesmos bits do Office):

```powershell
git clone https://github.com/7oolguy/MailSize.git
cd MailSize
py -m pip install pywin32==312
py -m mailsize
```

**Gerar a pasta do app** (usa o Visual Studio Build Tools, se instalado, para compilar o lançador):

```powershell
powershell -ExecutionPolicy Bypass -File build\build_windows.ps1   # sai em dist\MailSize\
```

Com Python 64 bits sai a build x64; com Python 32 bits, a x86 (`$env:PYTHON` aponta para o `python.exe` a usar).

**Testes:** `py tests\test_categories.py`.

**Publicar uma versão:**
1. Trabalhe na branch `develop` e suba a versão em `mailsize/__init__.py` (`__version__`).
2. Abra um Pull Request de `develop` para `main`. O check `main-guard` exige origem `develop` e uma versão nova.
3. O merge em `main` dispara o `release.yml`. O GitHub compila x64 e x86 no Windows, testa se o executável abre, calcula os SHA-256 e cria a Release `v<versão>` com os dois zips.

## Como funciona por dentro

| Arquivo | Papel |
|---|---|
| `mailsize/__main__.py` | Janela (Tkinter): tabela Caixa › Ano › Pasta, ações, confirmações, progresso |
| `mailsize/scanner.py` | Lê todas as caixas e pastas do perfil via MAPI com `MDB_ONLINE` (direto do servidor, não da cópia em cache); fallback para Outlook COM |
| `mailsize/backup.py` | Cópias em paralelo (uma sessão MAPI por cópia), grava `.msg` com `OpenIMsgOnIStg` + `CopyTo`, verifica, apaga com `DELETE_HARD_DELETE` |
| `mailsize/restore.py` | Restauração: cria cada email de volta na pasta de origem com `CreateMessage` + `CopyTo` a partir do `.msg` |
| `mailsize/restore_dialog.py` | Janela de escolha das pastas a restaurar |
| `mailsize/categories.py` | Regras de categoria (sem IA) |
| `mailsize/view.py` | Visualização HTML de cada email (CSP, imagens inline embutidas) |
| `mailsize/index.py` | `index.html` de pesquisa e seus dados |
| `mailsize/environment.py` | Verifica Outlook clássico, perfil e bits do Office |

Por que MAPI e não a automação do Outlook (COM)? Em modo cache, o Outlook guarda no PC só os meses mais recentes; o MAPI com `MDB_ONLINE` lê **tudo do servidor**, inclusive anos que não estão no PC. A automação COM não consegue abrir esses emails antigos.
