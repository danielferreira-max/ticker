# Ticker Vencedor — Browser + Google Apps Script

Projeto completo, com comentários em português. Usa **Chromium/Playwright** para consultar as 5 pesquisas Google autorizadas e a homepage do Pplware, e mantém o **Apps Script** anterior para recolher menções, dados financeiros públicos, aplicar as verificações possíveis e enviar relatórios por email.

## O que está incluído

- `scraper.mjs`: browser real, abre as seis páginas, segue até 12 artigos editoriais por origem, lê o corpo e procura `datePublished`, guarda menções e todos os estados de erro.
- `.github/workflows/browser.yml`: executa o browser diariamente e permite execução manual no GitHub Actions.
- `data/latest.json`: exemplo inicialmente vazio, substituído automaticamente pelo browser.
- `apps-script/ticker.gs`: **código completo** do Google Apps Script, com os 27 filtros originais e integração opcional com o browser. Substitui integralmente o teu `ticker.gs`.
- `package.json`: instala o Playwright no Node.js.
- `test-integration.cjs`: teste local sem Internet do importador e da restrição às seis fontes.
- `run-local-windows.bat`: executa o browser localmente no Windows (requer Node.js).

## Instalação recomendada: sem chaves pagas e com automatização no GitHub

1. Cria um repositório **público** no GitHub, por exemplo `ticker-browser-6`. Atenção: os artigos e o relatório JSON vão ficar públicos; **não coloques chaves nem dados privados no repositório**.
2. Carrega os ficheiros deste projeto no repositório, mantendo exatamente a estrutura de pastas. O branch deve chamar-se `main` (ou adapta a ligação no passo 5).
3. Vai a `Settings → Actions → General` e verifica que o workflow tem autorização para escrever no repositório (`Workflow permissions → Read and write permissions`). Em alguns repositórios pode estar bloqueado por política da organização.
4. Vai a `Actions → Consultar seis fontes - Browser → Run workflow`. O workflow instala Node.js e Chromium, percorre as fontes e publica `data/latest.json` no branch.
5. No Google Apps Script, substitui **todo** o conteúdo de `ticker.gs` pelo ficheiro `apps-script/ticker.gs`.
6. Em `Definições do projeto → Propriedades do script`, acrescenta **uma** propriedade:

   - Nome: `TV_BROWSER_JSON_URL`
   - Valor: `https://raw.githubusercontent.com/TEU_UTILIZADOR/ticker-browser-6/main/data/latest.json`

   Substitui `TEU_UTILIZADOR` pelo utilizador GitHub verdadeiro e, se o repositório tiver outro nome, substitui `ticker-browser-6`. Não uses o URL de edição do GitHub (`.../blob/...`).
7. Guarda. Executa `testarBrowserTicker()` e confirma que aparece `snapshot.estado: "atual"`, seis fontes e o número de artigos.
8. Executa `executarTickerVencedor()` e acompanha com `estadoTickerVencedor()`. O acionador existente avança automaticamente por etapas; se precisares de nova pesquisa, executa `executarTickerVencedor()` após a anterior concluir.

**Agendamento:** o GitHub Actions corre aproximadamente às 08:05 UTC; o GitHub pode atrasar ou suspender tarefas agendadas em certos casos. O Apps Script só aceita snapshots com menos de 30 horas.

## Alternativa: executar localmente, sem GitHub Actions

```powershell
# Requer Node.js 20+ e acesso à Internet
npm install
npx playwright install chromium
npm run consultar
```

Abre `data/latest.json` para consultar o resultado. Para o Apps Script **consumir automaticamente** o ficheiro, o JSON precisa de estar publicado num endereço HTTPS compatível (o método documentado aqui é o GitHub público). O Apps Script não consegue ler ficheiros diretamente do disco do teu computador.

## Diagnóstico

- `consultada`: a origem abriu e foram encontrados resultados. Pode ainda haver artigos sem data/corpo confirmado.
- `parcial`: abriu, mas nenhum artigo passou a verificação de data e corpo.
- `bloqueada`: HTTP 401/403/429, CAPTCHA ou desafio. Não se tenta contornar o bloqueio.
- `extracao_incompleta`: a página abriu, mas nenhum link editorial foi identificado.
- `inacessivel`: falha de ligação, tempo limite ou outro erro.
- `browserSnapshot.estado=nao_configurado`: não foi definido `TV_BROWSER_JSON_URL`; o Apps Script continua a tentar HTTP.
- `browserSnapshot.estado=indisponivel`: URL errado, acesso negado ou JSON desatualizado. Volta a executar o workflow.

**Nota crítica sobre o Google:** o Playwright é um browser, não uma autorização especial para recolha automatizada. Se o Google impedir o acesso, esta ferramenta apenas regista o bloqueio. Não usa proxies, rotação de identidades, técnicas de stealth nem resolução de CAPTCHA.

## Limitações de âmbito e de finanças

- Descoberta **apenas** das cinco pesquisas Google com `qdr:w` e da homepage do Pplware, incluindo os artigos a que essas páginas ligam. A consulta é limitada a 12 artigos por origem por execução para respeitar limites práticos; não representa necessariamente todos os resultados disponíveis.
- Fontes externas (SEC, Yahoo, Stooq) são consultadas **somente** para obter informação das empresas mencionadas nos artigos autorizados; não podem acrescentar novas empresas.
- A lista de nomes da identificação automática não é exaustiva. Os artigos e os respectivos excertos ficam no JSON para revisão.
- Menções **não** são notícias favoráveis e **não** equivalem a empresas que passaram os filtros financeiros.
- Investimento: os dados gratuitos parciais **não** substituem informação cruzada obrigatória do Investing.com, Similarweb e outros critérios originais; um resultado `Sem vencedor` pode significar `verificação incompleta`.

## Segurança

- Não carregues o separador de chaves de API para o GitHub.
- O GitHub Actions usa automaticamente o `GITHUB_TOKEN` do próprio repositório para publicar o relatório; não precisas de criar uma chave de API para isso.
- Não existe lógica de contorno de CAPTCHAs ou controlos de acesso.
- Se precisares de resultados privados, usa um repositório privado e um endpoint autenticado próprio em vez do URL `raw.githubusercontent.com` público. Isso exige configuração adicional, fora desta versão sem chaves.

## Estrutura

```text
TickerBrowser6/
├── .github/
│   └── workflows/
│       └── browser.yml
├── apps-script/
│   └── ticker.gs
├── data/
│   └── latest.json
├── package.json
├── scraper.mjs
└── README.md
```

## Teste de código sem consultar a Internet

```bash
node --check scraper.mjs
node test-integration.cjs
```

Estes testes validam sintaxe JavaScript e integração com um JSON simulado. Não substituem um teste real dos sites nem garantem que o Google permita acesso.
