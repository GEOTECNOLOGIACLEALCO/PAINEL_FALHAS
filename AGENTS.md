# Clealco Geotecnologia - Diretrizes do Ecossistema de Voos e Processamentos

Este documento define a arquitetura, regras de ouro, fluxos de dados e comandos para agentes de IA e desenvolvedores que interagem com o sistema de monitoramento de voos de drones, falhas de plantio e publicações web da Clealco Geotecnologia.

---

## 1. Mapa de Diretórios e Papéis

### A. Backend & Ingestão Local
- **Pasta:** `W:\00-SITE QUALIDADE APLICACAO\Voo_e_processamentos_2.0`
- **Script Principal:** `2.0importos.py` (Flask + Robô Watchdog)
- **Ativador:** `INICIAR_SISTEMA.bat`
- **Assistente do Piloto (GUI):** `descarregar_voo.py` / `DESCARREGAR_VOO.bat` (Clealco Ingest em PyQt6)
  - Padroniza o descarregamento das fotos de campo (`IX-12-...`), base RTK e validação de FAs.
- **Funções:**
  - Monitora novos voos em `W:\01-DRONE\01-IMAGENS VOO\2026\1 - Não Processados`.
  - Verifica ortomosaicos (.tif), KMLs de talhões e arquivos de linhas/falhas.
  - Abate hectares e calcula saldo em `creditos_inforow.txt`.
  - Registra atividades em `BASE DE PROCESSAMENTOS.xlsx`.
  - Compila `dados.xlsx` para publicação e dispara `atualizar_dados.bat`.

### B. Publicador Web & Criptografia (Repositório Git)
- **Pasta:** `W:\00-SITE QUALIDADE APLICACAO\Voo_e_processamentosparagithub_2.0`
- **Script Compilador:** `atualizar_dados.py`
- **Script Automatizador:** `atualizar_dados.bat` (Git Pull, Compilação QGIS, Git Commit/Push)
- **Orquestrador Auxiliar:** `pipeline_clealco.py`
- **Frontend:** `index.html`, `service-worker.js`
- **Repositório Remoto:** `https://github.com/geotecnologiaclealco/PAINEL_FALHAS.git` (branch `main`)

### C. Fontes de Entrada na Rede Corporativa
- `W:\01-DRONE\01-IMAGENS VOO\2026\1 - Não Processados\creditos_inforow.txt` -> **FONTE RAIZ DO SALDO INFOROW**.
- `W:\01-DRONE\01-IMAGENS VOO\2026\1 - Não Processados\BASE DE PROCESSAMENTOS.xlsx` -> Fila e histórico de voos.
- `W:\15-SETOR\BRUNO\Base_Pos\dados_pos_plantio.xlsx` -> **FONTE OFICIAL DO PÓS-PLANTIO (SOMENTE LEITURA)** — aba `Dados Detalhados`, filtrado para `Tipo Operação = PÓS-PLANTIO` via cópia temporária (PROIBIDO alterar, salvar ou excluir).
- `M:\17-Estudo de Arrendamentos\Status de Estudos.xlsx` -> Cadastro oficial de FAs, fazendas e parceiros.
- `M:\17-Estudo de Arrendamentos\SHP_CLEALCO.shp` -> Base cartográfica de talhões.
- `W:\01-DRONE\08-BANCO DE DADOS\2026\Falhas` -> Bases consolidadas de falhas.

---

## 2. As Quatro Regras de Ouro (Anti-Perda)

### 🥇 Regra 1: Saldo de Créditos Inforow
- **NUNCA** edite apenas `dados.xlsx` ou `index.html`. O script `2.0importos.py` lê periodicamente `creditos_inforow.txt` e sobrescreve `dados.xlsx`.
- **Como alterar com segurança:**
  Sempre use o utilitário:
  ```powershell
  & "C:\Program Files\QGIS 4.2.1\apps\Python312\python.exe" pipeline_clealco.py set-creditos <VALOR> --compile
  ```
  Ele atualiza simultaneamente:
  1. `creditos_inforow.txt` (Fonte raiz)
  2. `dados.xlsx` (Aba `CONFIG`, célula `A2`)
  3. `index.html` (Fallbacks)
  4. `dados_injetados.js` (Criptografia AES-GCM)

### 🥈 Regra 2: Interpretador Python Correto
- **SEMPRE** execute os scripts geoespaciais e de compilação utilizando o Python do QGIS:
  `C:\Program Files\QGIS 4.2.1\apps\Python312\python.exe`
- O Python padrão do Windows não possui `osgeo`, `ogr`, `gdal`, `geopandas` ou `cryptography`, o que causa falhas silenciosas na compilação do mapa e dos dados criptografados.

### 🥉 Regra 3: Criptografia e Service Worker
- Os dados do painel web são criptografados com **AES-GCM (PBKDF2-SHA256)** usando a chave de acesso corporativa configurada em `config_seguranca_local.json` (`CHAVE_ACESSO_CLEALCO`).
- Ao recompilar dados para a web, o `service-worker.js` deve ser incrementado (ex: `clealco-voos-v3715`) para que os navegadores dos usuários e celulares descarreguem o cache antigo.

### 🏅 Regra 4: dados.xlsx é Derivado e Ignorado
- O arquivo `dados.xlsx` é localmente gerado pelo backend a partir das bases oficiais.
- **NÃO** tente comitar `dados.xlsx` no Git (ele está no `.gitignore` por proteção de dados corporativos). Apenas os arquivos criptografados (`dados_injetados.js`, `dados_mapa_voos.js`, etc.) sobem para o GitHub.

### 💎 Regra 5: Fonte Oficial de Realizado de Falhas (W:\01-DRONE\08-BANCO DE DADOS\2026\Falhas)
- **FONTE DE VERDADE ABSOLUTA:** O Realizado de Falhas no Painel Web (Cards de Metas, Tabela de Acompanhamento e Gauges/Velocímetros) é alimentado e referenciado **exclusivamente** pelo Banco de Dados de Falhas:
  `W:\01-DRONE\08-BANCO DE DADOS\2026\Falhas`
- **Classificação:**
  - Arquivos `20XXXX.csv` (6 dígitos iniciando em `20`): **Próprias**.
  - Arquivos `30XXXX.csv` (6 dígitos iniciando em `30`): **Terceiros / Fornecedores**.
- **Coerência Geral:** Todo número de hectare realizado deve espelhar a soma dos CSVs dessa pasta, garantindo que os Cards de Metas, os Indicadores de Falhas no Plantio e os Velocímetros estejam sempre perfeitamente alinhados.

### 🛡️ Regra 6: Isolamento de Credenciais e Segredos (config_seguranca_local.json)
- **PROIBIDO COMMITAR SENHAS NO GIT:** Senhas, chaves de API e segredos nunca devem ser colocados diretamente no código-fonte versionado.
- Todas as credenciais ativas ficam no arquivo local desvinculado `config_seguranca_local.json` (ignorado pelo `.gitignore`), contendo:
  * `CHAVE_ACESSO_CLEALCO`: Senha corporativa para cifrar/decifrar os dados da aplicação.
  * `ARABLE_API_KEY`: Chave de autenticação da API meteorológica Arable Cloud.
- O template seguro para novas instalações é mantido em `config_seguranca_exemplo.json`.
- Arquivos `.env`, `*.env` e `config_seguranca_local.json` devem permanecer rigorosamente listados no `.gitignore`.

### 🔒 Regra 7: Sanitização de Inputs (Anti-XSS) e Rate Limiting
- Todo texto ou input digitado pelo usuário (como termos de busca e filtros do Backlog) deve ser tratado com `escapeHtml()` antes de ser inserido no DOM via `innerHTML`, eliminando riscos de Cross-Site Scripting (DOM XSS).
- O modal de desbloqueio com senha deve operar com rate limiting (máximo de 5 tentativas consecutivas com bloqueio de 60 segundos) e um atraso deliberado de 400ms para mitigar ataques de enumeração e força bruta por análise de temporização (timing attacks).

### 📦 Regra 8: Proteção de Planilhas Sensíveis e Confirmação Obrigatória de Backup
- Planilhas de planejamento com dados cadastrais de parceiros (`doc_planilhas/`) são restritas ao ambiente corporativo interno (`W:\15-SETOR\FABIANO\Voo_e_processamentos_2.0\Doc\Backup_Planilhas_Plantio_2026\`) e não devem ser rastreadas pelo Git.
- **PERGUNTA OBRIGATÓRIA ANTES DE ALTERAÇÃO GRANDE:** Sempre que uma solicitação envolver modificação de grande porte (layout/estrutura do painel, arquitetura, segurança, fluxos críticos ou múltiplos blocos do sistema), o agente **DEVE perguntar ao usuário antes de editar** se deseja gerar/atualizar o backup (cópia física dedicada + tag Git permanente, ex: `backup-pre-alteracao`) e aguardar a confirmação.

### 🧬 Regra 9: Autocura e Resiliência da Base (dados.xlsx)
- O backend `2.0importos.py` lê as planilhas de planejamento diretamente de `W:\15-SETOR\FABIANO\Voo_e_processamentos_2.0\Doc\Backup_Planilhas_Plantio_2026` (com fallback ao backup mestre), preserva a aba `POSTERGADOS_2_CORTE` em `dados.xlsx` e filtra CSVs em `2026\Falhas` exigindo código numérico de FA (`^\d+`).
- Na etapa de publicação, `atualizar_dados.py` também mantém fallbacks autônomos para restaurar os talhões do Backlog e as fazendas postergadas de 2º corte, garantindo integridade total no PWA.

### Regra 10: Publicação Inteligente por Hash (Sem Commits Vazios)
- `atualizar_dados.py` calcula hashes SHA-256 dos dados reais em `cache_sync_hashes.json` (ignorado pelo `.gitignore`), usando ordenação determinística de listas e janela de 30 minutos para consultas à API Arable.
- Arquivos `.js` e a versão do `service-worker.js` só são reescritos e commitados no GitHub quando houver alteração real de voos, CSVs, créditos, mapas ou clima, evitando dezenas de commits vazios por passagem de relógio.

### Regra 11: Pós-Plantio Oficial (Somente Leitura na Base do Bruno)
- A fonte oficial de área e talhões de **Pós-Plantio** (usada tanto por `atualizar_dados.py` quanto por `2.0importos.py` na geração do `dados.xlsx`) é exclusivamente `W:\15-SETOR\BRUNO\Base_Pos\dados_pos_plantio.xlsx` (aba `Dados Detalhados`).
- **PROIBIÇÃO ABSOLUTA:** Nunca alterar, salvar, mover ou excluir `dados_pos_plantio.xlsx`. A leitura deve ocorrer sempre via cópia temporária e `openpyxl(..., read_only=True, data_only=True)`.
- **Filtros obrigatórios:** Aceitar apenas linhas com `Tipo Operação == "PÓS-PLANTIO"` (ignorar `PRÉ-PLANTIO` e linhas de `TOTAL`), aplicar conversão de FA `202817 -> 302817` e classificar Própria vs Terceiros via `eh_fa_propria()`.
- A planilha legada `Banco de dados de atividades.xlsm` não vincula mais o acumulado de Pós-Plantio (permanecendo apenas como fallback caso haja necessidade de série semanal/mensal histórica).

### Regra 12: Clima & Chuvas (Arable Cloud + ERA5), Radar Ampliável e Notificação HTML
- `atualizar_dados.py` consulta a `api/v2/data/daily` das estações físicas Arable (`D010038` Clementina, `D010089` Queiroz e `D010071` Penápolis) e complementa os meses pré-instalação (Jan–Mai/2026) com histórico de satélite **ERA5** em cache local (`cache_era5_clima.json`, ignorado no `.gitignore`), consolidando também a média em `consolidado_polo_geral`.
- No painel `Clima & Chuvas` (`index.html`), o Polo Geral usa a média das 3 estações, o card `Acumulado Mês` exibe somente chuva observada real (sem somar previsão futura), a trafegabilidade 48h prioriza telemetria física Arable e o gráfico mensal oferece visão `Ano 2026`, `Safra 26/27`, `Saldo de Água` (ETc), `Comparar 3 Regiões` e legenda simplificada.
- O Radar Meteorológico conta com os botões **Estender Mapa** (`lg:col-span-7` para `lg:col-span-12` + ajuste do Histórico 14d em grade) e **Tela Cheia** (reutilizando `.mapa-fullscreen-mode`, saída no topo ou `ESC`), além da legenda completa RainViewer Universal Blue incluindo **Garoa** (cinza) e **Tempestade / Granizo** (rosa).
- `2.0importos.py` envia notificações corporativas de conclusão de mosaico `.tif` via Outlook usando template `mail.HTMLBody` em paleta institucional Clealco.

### Regra 13: Assistente "Pergunta à IA" (Híbrido: Gemini Travado no Painel + Motor Local)
- O portal exibe o botão flutuante **Pergunta à IA** (`btn-chatbot-clealco`) somente após o desbloqueio AES-GCM em `habilitarChatbotClealco()`, com CSS blindado contra sobrescritas de `body.light-theme` e layout enxuto (saudação curta + 4 atalhos iniciais).
- As perguntas passam por `chatMontarContextoPainel()`, que extrai somente números reais da sessão (Pós-Plantio Base Bruno, Backlog, FAs/Fazendas detectadas, InfoRow, Falhas 2026 + Histórico 2021–2026 e Clima/Arable) e envia ao Cloudflare Worker `https://clealco-assistente-ia.fabianocastro93.workers.dev` (`W:\15-SETOR\FABIANO\Voo_e_processamentos_2.0\cloudflare_worker\worker.js`).
- **Segurança obrigatória:** `GEMINI_API_KEY` fica protegida como `Secret` na Cloudflare (nunca no `index.html`/GitHub), CORS restrito a `https://geotecnologiaclealco.github.io`, modelo `GEMINI_MODEL=gemini-3.5-flash-lite` e `SYSTEM_INSTRUCTION` travada no servidor proibindo inventar valores ou responder assuntos fora do painel.
- Em caso de falha de rede ou cota, `enviarPerguntaChatbot()` aciona automaticamente a contingência offline via `processarPerguntaChatbotLocal()`.

---

## 3. Comandos Rápidos com `pipeline_clealco.py`

| Objetivo | Comando |
| :--- | :--- |
| **Checar Saúde e Sincronia** | `& "C:\Program Files\QGIS 4.2.1\apps\Python312\python.exe" pipeline_clealco.py status` |
| **Ajustar Créditos Inforow** | `& "C:\Program Files\QGIS 4.2.1\apps\Python312\python.exe" pipeline_clealco.py set-creditos 10713.75 --compile` |
| **Inspecionar Dados Injetados** | `& "C:\Program Files\QGIS 4.2.1\apps\Python312\python.exe" pipeline_clealco.py decrypt injetados` |
| **Inspecionar Mapa de Voos** | `& "C:\Program Files\QGIS 4.2.1\apps\Python312\python.exe" pipeline_clealco.py decrypt mapa` |
| **Recompilar Dados Web** | `& "C:\Program Files\QGIS 4.2.1\apps\Python312\python.exe" pipeline_clealco.py compile` |
| **Sincronizar e Enviar GitHub** | `& "C:\Program Files\QGIS 4.2.1\apps\Python312\python.exe" pipeline_clealco.py sync` |
| **Diagnosticar Ambiente** | `& "C:\Program Files\QGIS 4.2.1\apps\Python312\python.exe" pipeline_clealco.py diagnose` |

---

## 4. Fluxo de Vida do Dado (Resumo)
```text
Drone no Campo ➔ Pasta '1 - Não Processados' ➔ 2.0importos.py ➔ dados.xlsx ➔ atualizar_dados.bat ➔ atualizar_dados.py ➔ dados_injetados.js (AES) ➔ GitHub ➔ GitHub Pages (PWA)
```
