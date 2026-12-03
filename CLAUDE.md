# Controle de Ofurôs — Pousada Marie Claire

App só de **Ofurôs** (agendamento, alarmes, taxas, estatísticas, relatório por funcionário, PDF).
Revisão dos apartamentos, pendências, gerência (agenda e compras) e diretrizes **foram migrados** para o app de gestão: https://pousada-marie-claire.web.app. O cabeçalho do app tem um link discreto para ele.
**Mais de uma pessoa (e mais de um Claude) altera este app.** Este repositório é a ÚNICA fonte do código.

## Quem mexe
- Diretoria (diretoria@pousadamarieclaire.com)
- Operacional (operacional@pousadamarieclaire.com)

## Estrutura
| O quê | Onde |
|---|---|
| Telas (HTML/CSS/JS num arquivo só) | `index.html` → publicado no GitHub Pages: https://diretoriamc.github.io/revisao-geral-pousada/ (só Ofurôs) |
| Backend (Google Apps Script, ligado à planilha) | `apps-script/Código.js` (+ `appsscript.json`, `.clasp.json`) |
| Dados | Planilha Google `1o5hHmEGCsC0eQThEyilDgt92vdTYQvtXN6TYxF7J-_w` (aba viva: **Ofurôs**. As demais — Painel, Histórico, Pendências, Histórico Pendências, Diretrizes, Compras e Orçamentos, Trocas Cartuchos, Agenda Gerência — estão **congeladas como arquivo**: não escreva nelas) |
| Fotos | Pasta do Drive referida em `PASTA_RAIZ_DRIVE` no backend |
| URL do backend | `SCRIPT_URL` em `index.html` (implantação fixa; o ID não muda a cada deploy) |

## Regras de trabalho (obrigatórias)
1. **Antes de editar:** o gancho de início de sessão já faz `git pull` e lista o que a outra pessoa mudou. Leia essas mudanças. Se ele avisar de conflito ou alterações não commitadas, resolva primeiro.
2. A cada mensagem do usuário, o gancho confere o GitHub de novo. Se aparecer "🔄 alteração(ões) feitas por OUTRA pessoa", **leia o commit (`git show <hash>`) antes de continuar**, porque o arquivo que você tinha em mente pode ter mudado.
3. Edite **somente** `index.html` e `apps-script/`. Não existem outras cópias válidas. As pastas antigas fora deste repositório (`formulario_revisao_geral.html`, `apps_script_revisao.js`, `apps-script-clasp-real/`) estão obsoletas.
4. Teste antes de publicar: sirva localmente (`python -m http.server` na pasta) e abra `index.html`; leituras usam o backend real, então **não** faça testes de gravação com dados falsos sem apagá-los depois.
5. Publique sempre com `./publicar.sh "mensagem clara do que mudou e por quê"`. Ele faz commit, pull, push e, se `apps-script/` mudou, `clasp push` + deploy e espera a nova versão responder. A mensagem do commit é como o outro Claude fica sabendo da mudança, então escreva-a para ser entendida sem contexto.
6. Commits pequenos e frequentes; nunca `git push --force`.

## Cuidados técnicos
- Células da planilha gravadas como texto (`setNumberFormat('@')`) para datas/horas não virarem números.
- Escritas no backend usam `LockService`.
- Backend congelado: as ações de revisão, pendências, diretrizes, serviços gerais, trocas de cartucho, compras e agenda (e o caminho padrão de "salvar revisão") devolvem `{status:'erro', msg:'Esta parte foi migrada...'}` sem gravar (`ACOES_MIGRADAS` / `respostaMigrada` em `Código.js`). Os GET de leitura seguem funcionando como arquivo, e `exportar_migracao` também. Seguem ativos: `ofuros`, `ofuro_*`, `upload_foto`/`upload_foto_pendencia` (fotos do app de gestão) e `notificar_revisao` (só envia e-mail à diretoria, não grava).
- `doPost` recusa ações desconhecidas e revisões sem apartamento (evita linhas lixo quando uma versão velha do backend recebe uma ação nova durante a propagação do deploy). Depois de publicar o backend, espere a nova versão responder antes de testar gravações.
- Alarmes dos ofurôs (30 min antes, ligar p/ restaurante 5 min depois, desligar ofurô 1h depois) rodam no navegador: só tocam com o app aberto.
- O app não tem login: quem tem o link usa. Nomes de quem fez são digitados.
- Comissões de ofurô são calculadas a partir do histórico da aba Ofurôs: nunca apague registros antigos.
- Deploy do backend executa como quem publicou (`executeAs: USER_DEPLOYING`). Se outra conta publicar, o app passa a rodar como ela (e-mails de aviso saem dessa conta); essa conta precisa ser editora da planilha e da pasta de fotos e ter autorizado o script uma vez no editor do Apps Script.

## Contas e ferramentas necessárias em cada máquina
- `git` + GitHub CLI (`gh auth login --web`) com uma conta que seja colaboradora de `diretoriaMC/revisao-geral-pousada`.
- `clasp` (`npm i -g @google/clasp`, depois `clasp login`) com uma conta Google editora da planilha.
- Claude Code aberto **nesta pasta** (para os ganchos de `.claude/settings.json` funcionarem).
