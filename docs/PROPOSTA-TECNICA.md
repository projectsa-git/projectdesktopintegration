# Proposta Técnica — Add-in Microsoft Project Desktop → Microsoft Dataverse

**Produto:** Project Dataverse Publisher (alinhado ao produto existente **OnePlanner PPM**)
**Cliente:** ProjectSA / OnePlanner PPM
**Autor:** Claudio (especialista VSTO / Dataverse / M365)
**Data:** 2026-06-27 · **Versão:** 2.0 (revisada após (a) revisão técnica adversarial e (b) recebimento do schema real `psa_pwa_*`)
**Status:** 🟡 **Aguardando validação — não iniciar codificação antes da aprovação desta proposta**

---

## 0. Sumário executivo

Permitir que usuários publiquem, a partir do **Microsoft Project Desktop**, o projeto aberto (projeto, tarefas, **atribuições**, recursos, **dados time-phased**, **baselines**, **vínculos de tarefas** e log de sincronização) diretamente em uma base **Microsoft Dataverse**, com **republicação sem duplicidade** (upsert).

> **Duas descobertas que definem esta proposta:**
>
> 1. O material enviado (`ProjectAddIn.zip` + capturas) **não é um mockup** — é um **add-in VSTO já existente e maduro** (**OnePlanner PPM / "Project Sync"**, ClickOnce v1.0.0.38) que **já implementa grande parte do fluxo** (login MSAL, leitura de metadados, publicação de projeto/tarefa/recurso, mapeamento, logging, ClickOnce). A análise foi feita por **engenharia reversa dos metadados** do `ProjectAddIn.dll` (sem código-fonte no pacote).
> 2. O schema Dataverse de destino informado pelo cliente é uma **réplica do schema PWA (Project Web App)** em Dataverse, com prefixo **`psa_pwa_`** — e **não** as tabelas `psa_desktop_*` que o binário atual utiliza. Esse schema PWA **já contém, nativamente, as tabelas que faltavam** no add-in atual: **atribuições, time-phased de tarefa e de atribuição, baselines (projeto/tarefa/atribuição) e baselines time-phased, vínculos de tarefas e a dimensão de tempo (TimeSet)**.

**Recomendação central:** **estender** o add-in existente — **retargetando** a gravação para o schema `psa_pwa_*` e **adicionando** os extratores/publicadores de **atribuições, time-phased, baselines e task-links**, além de `$batch`, resiliência a throttling (429) e telas de mapeamento. Reaproveita-se toda a fundação comprovada (MSAL, DataverseService, repositórios, ribbon, mapeamento, logging, ClickOnce).

---

## 1. Como as referências foram analisadas

| Referência | Conteúdo | Extraído |
|---|---|---|
| `Doc1.docx` (3 imagens) | Screenshots do Project Professional | Ribbon real (`OnePlanner PPM`), diálogo de config com marca **oneplanner** apontando p/ `https://oneplannerppm-dev.crm2.dynamics.com/`, login Microsoft (MSAL account picker) |
| `ProjectAddIn.zip` | Pacote ClickOnce x64 + ARM64 (Release 2026-06-25) | Binários, `defaults.json`, `ProjectAddIn.dll.config`, `Install.ps1`, `README-PUBLISH.md`, certificado |
| `ProjectAddIn.dll` | 312 tipos (descompilação de metadados .NET + heap de strings) | Arquitetura, serviços, repositórios, modelos, estratégia de auth e de upsert |
| **Lista de tabelas Dataverse** (captura do maker portal) | Tabelas `psa_pwa_*` | **Schema de destino real (PWA replicado em Dataverse)** |

> Não havia **código-fonte** no pacote — apenas binários. A arquitetura foi reconstruída por engenharia reversa, **suficiente para a proposta**, mas **o código-fonte original será necessário para a implementação** (ver Seção 13). O `README-PUBLISH.md` do pacote referencia o caminho de build `D:\Projetos\Nebert\addproject` — **é o caminho da máquina de build do dev original**, não uma garantia de acesso ao repositório; precisa ser confirmado.

---

## 2. Base existente (OnePlanner PPM) — o que já está pronto e o que falta

### 2.1 Camadas já implementadas (confirmadas no binário)

```
ProjectAddIn (VSTO, .NET Framework, ClickOnce)
├── RibbonADDIn  → aba "OnePlanner PPM": grupos Conexão/Projeto/Recursos/Ajuda
│                  botões Conectar, Publicar, Salvar Modelo, Sincronizar,
│                  Carregar, Desvincular, Configurações, Config.Projetos,
│                  Config.Tarefas, Sincronizar Dados, Ajuda
├── Services/  DataverseService (Web API v9.2 + MSAL), DataverseMetadataService,
│              ProjectServices, TaskService, ResourceService,
│              ProjectPublishingService, PublishHelpers,
│              SharePointService / SharePointProjectFileService,
│              ProjectCheckoutService / CheckoutOrchestrator / ProjectSessionManager,
│              ProjectLoadingService, DiagnosticLogger / LogService
├── Repository/  ProjectRepository, TaskRepository, ResourceRepository,
│                TaskCustomFieldsRepository, LogRepository (upsert por GUID)
├── Models/  PsaDesktopProject, PsaDesktopTasks, Psa_DesktopTasksCustomFields,
│            PsaDesktopResources, PsaDesktopLog, DataVerseUsers, ...
└── Forms/  ConnectDataverseForm, ProjectPsaConfigurationForm,
           ProjectFieldMappingForm, TaskFieldMappingForm,
           ProjectsListForm(New), PublishProgressForm,
           FormSincronizarRecursos, CheckInDialogForm
```

### 2.2 Estratégias já adotadas (confirmadas)

- **Auth:** MSAL.NET. **Há um id de cliente público de exemplo da Microsoft** (`51f81489-12ee-4a9e-aaae-a2591f45987d`) presente no heap de strings (constante `DataverseService.CLIENT_ID`), `redirect_uri = http://localhost`, escopo Dataverse construído dinamicamente como `{orgUrl}/.default`, fluxo interativo. **Existe também um caminho confidencial** para SharePoint/Graph: o binário contém `AcquireTokenForClient` e o `app.config` define `SharePointAppClientSecret` (atualmente vazio) — ver achado de segurança S3.
- **Web API:** `/api/data/v9.2/`, `@odata.bind` para lookups, `Prefer: odata.include-annotations="*"`. (`OData-Version`/`OData-MaxVersion` são headers padrão recomendados.)
- **Upsert (anti-duplicidade):** **query-then-write** — `GET ?$filter=psa_*guid eq '...'` e então `POST`/`PATCH`. **Não usa Alternate Keys nem Upsert nativo. Não há `$batch`. Não há tratamento explícito de 429/Retry-After.**
- **Metadados:** `EntityDefinitions` + `Attributes`. Nomes de tabela resolvidos por **Environment Variables** do Dataverse, com fallback p/ `defaults.json`/`app.config` (hoje apontando para `psa_desktop_*`).
- **Distribuição:** ClickOnce + certificado self-signed; `Install.ps1` instala o `.cer` em **Root/LocalMachine** e roda `setup.exe`. Builds x64 e ARM64.

### 2.3 Funcionalidades-bônus existentes (preservar): SharePoint (.mpp), check-in/out com recuperação de órfãos, abrir-projeto-do-Dataverse (round-trip), salvar-como-modelo, mapeamento recurso↔usuário Dataverse, log no Dataverse.

### 2.4 Gap analysis (vs. requisitos + schema `psa_pwa_*`)

| # | Requisito | Status na base atual | Schema `psa_pwa_*` tem tabela? | Ação |
|---|---|---|---|---|
| 1 | **Time-phased** (tarefa e atribuição) | ❌ Ausente (nenhum uso de `TimeScaleData`) | ✅ `psa_pwa_tasktimephased`, `psa_pwa_assignmenttimephased`, `psa_pwa_timeset` | **Construir** extrator + publicador |
| 2 | **Atribuições** como registros discretos | ❌ Ausente (só `psa_resourcenames` em texto) | ✅ `psa_pwa_assignments` | **Construir** |
| 3 | **Baselines** (projeto/tarefa/atribuição) + baseline time-phased | ⚠️ Hoje em colunas inline `Baseline1..10` no schema desktop | ✅ `psa_pwa_projectbaselines`, `psa_pwa_taskbaselines`, `psa_pwa_assignmentbaselines`, `psa_pwa_taskbaselinetimephased`, `psa_pwa_assignmentbaselinetimephased` | **Construir** (com `BaselineNumber`) |
| 4 | **Vínculos de tarefa** (predecessoras/sucessoras) | ⚠️ Hoje texto `psa_predecessors`/`psa_successors` | ✅ `psa_pwa_tasklinks` | **Construir** (links discretos) |
| 5 | **`$batch`** (lotes) | ❌ Ausente (registro-a-registro) | — | **Construir** BatchService |
| 6 | **429 / Retry-After / backoff** | ❌ Ausente | — | **Construir** ThrottlingHandler |
| 7 | **Alternate Keys / upsert robusto** | ❌ Usa query-then-write | depende de criação de chaves | **Construir** (com chave surrogate — Seção 8.1) |
| 8 | **UI de mapeamento** p/ atribuições, time-phased, baselines | ❌ Só projeto e tarefa | — | **Construir** |
| 9 | **Retarget de `psa_desktop_*` → `psa_pwa_*`** | ❌ Aponta p/ desktop | — | **Reconfigurar** + reescrever conversores |

---

## 3. Arquitetura escolhida

**VSTO Add-in para Microsoft Project Desktop (C#/.NET Framework)**, estendendo a solução existente. **Office.js/task pane não é a arquitetura principal** — o Project não tem API JavaScript própria; acesso a tarefas, atribuições e **time-phased** exige **COM Interop (`Microsoft.Office.Interop.MSProject`)**, viável apenas em VSTO/COM Add-in desktop.

```
Project Desktop (COM/STA)  ──Interop──▶  ProjectAddIn (VSTO, .NET FW 4.7.2/4.8)
                                          ├ AddIn: ThisAddIn, Ribbon, TaskPane★, Forms
                                          ├ ProjectReader: Project/Task/Resource +
                                          │   Assignment★ / TimePhased★ / Baseline★ / TaskLink★ extractors
                                          ├ Mapping: profiles + validator (proj/tarefa/atrib★/timeph★)
                                          ├ Dataverse: Client(v9.2), Metadata, Upsert,
                                          │   BatchService($batch)★, ThrottlingHandler(429)★
                                          ├ Authentication: MsalAuthService, TokenCache(DPAPI)
                                          ├ Configuration: ConnectionSettings, SecureSettingsStore(DPAPI)
                                          └ Logging: LogService/SyncLog (local %AppData% + Dataverse, com redação)
                                                       │ HTTPS (OAuth Bearer)
                                                       ▼
                       Dataverse Web API /api/data/v9.2  →  schema psa_pwa_* (PWA)
                                 ★ = entregas novas desta proposta (inclui TaskPane)
```

**Princípios de execução (corrigidos após revisão técnica):**
- **Afinidade STA do COM:** o modelo de objetos do Project é **STA/apartment-bound**. **Regra obrigatória:** ler **todos** os dados COM para **DTOs CLR puros na thread de UI (STA)** e só então passar os DTOs para a camada de rede assíncrona. **Nunca** retomar uma continuação que toca COM em thread de pool (evita `RPC_E_WRONG_THREAD`); usar/capturar o `SynchronizationContext` da UI e cuidar do `ConfigureAwait` em código que toca Interop.
- **Liberação de COM:** liberar apenas os RCWs **que você criou/obteve** (`Tasks`, `Task`, `Assignments`, `Assignment`, `TimeScaleData`, `TimeScaleValues`, itens) em **ordem reversa**; **não** liberar o `Application`/`ActiveProject` (propriedade do host — pode desestabilizar o Project). Em loops longos de extração, `Marshal.FinalReleaseComObject` + `GC.Collect()`/`WaitForPendingFinalizers()`. A heurística "evitar duplo-dot" é guia, **não** garantia (em especial iterando coleções).
- **Camadas desacopladas:** nenhuma chamada COM na camada de rede.

---

## 4. Tecnologias utilizadas

| Camada | Tecnologia | Observação |
|---|---|---|
| Add-in | **VSTO Add-in (C#)** modelo oficial "VSTO Add-in for Project" | VS 2022 + workload *Office/SharePoint development* |
| Runtime | **.NET Framework 4.7.2 / 4.8** | VSTO não existe em .NET 5+/Core |
| Interop | `Microsoft.Office.Interop.MSProject` com **Embed Interop Types = true** (NoPIA) | **PIA não é pré-requisito de runtime** no cliente. Fixar a referência na versão do **Project 2016** (mais antigo suportado) p/ evitar `MissingMethodException` em versões antigas |
| UI | Ribbon + **Custom Task Pane (WinForms)** + diálogos | Reaproveita ribbon existente |
| Auth | **MSAL.NET** + extensão de cache | Public client, fluxo interativo, **WAM/broker** quando disponível |
| HTTP | `HttpClient` + `DelegatingHandler` (resiliência + redação de logs) + **Newtonsoft.Json** | Já presentes |
| Dataverse | **Web API OData v4 — `/api/data/v9.2`** | Metadata, CRUD, `$batch`, Alternate Keys |
| Config/segredos | **DPAPI** (`ProtectedData`) e/ou **Windows Credential Manager** | Nunca texto puro |
| Logging | `DiagnosticLogger` existente (ou Serilog) com **máscara de segredos** | `%AppData%\ProjectDataversePublisher\Logs` + tabela de log |
| Testes | **xUnit/NUnit** + **Moq** + harness contra sandbox Dataverse | UnitTests + IntegrationTests |
| Distribuição | **ClickOnce** (atual), opção **MSI/Intune** | Assinatura recomendada com **certificado de CA confiável** |

---

## 5. Versões suportadas do Microsoft Project Desktop

| Item | Suporte-alvo (a validar em testes — ver Seção 1, base é engenharia reversa) |
|---|---|
| **Edições** | Project **Professional** e **Standard** desktop / Project Online Desktop Client (M365) |
| **Versões** | Project **2016 / 2019 / 2021 / 2024** e **Microsoft 365** (clique-para-executar) |
| **Bitness** | **64 bits** (alvo principal) e **ARM64** (build dedicado existe; Interop em ARM64 é menos testado — risco R10). 32 bits sob demanda |
| **SO** | Windows 10 21H2+ / Windows 11 |
| **Pré-requisitos no cliente** | .NET Framework 4.7.2+, **VSTO Runtime**, VC++ redistributable (MSAL). *(Interop embarcado — sem PIA.)* |

---

## 6. Estratégia de autenticação

```
[Login Microsoft] → MSAL.NET public client
   ├─ WAM/broker (se disponível): SSO com a conta do Windows
   └─ fallback: system browser/webview com PKCE
→ AcquireTokenInteractive(scope = {orgUrl}/.default)   // orgUrl = host configurado (ex.: *.crm2.dynamics.com)
→ Bearer → Dataverse Web API (em nome do usuário, permissões delegadas)
→ AcquireTokenSilent (cache); fallback interativo
```

- **Public client, sem client secret** para o **Dataverse** (conforme regra). O **escopo é construído em runtime** como `{orgUrl}/.default` a partir do host configurado — **não** há host fixo (o ambiente do cliente está em `crm2.dynamics.com`, não `crm.dynamics.com`).
- **Token cache seguro:** `Microsoft.Identity.Client.Extensions.Msal` com **DPAPI**. Nunca persistir token em texto puro.
- **App Registration dedicado (Entra ID) — GATE OBRIGATÓRIO de pré-produção** (não opcional):
  - Plataforma *Mobile and desktop applications* com **dois** redirect URIs: **(a)** loopback `http://localhost` (fallback browser) e **(b)** broker WAM `ms-appx-web://microsoft.aad.brokerplugin/{client_id}`. *(O redirect difere entre o caminho WAM e o browser; PKCE aplica-se ao caminho browser/webview — no WAM o broker faz a troca do código.)*
  - **"Allow public client flows" = Yes**.
  - Permissão delegada **Dynamics CRM → `user_impersonation`** (em runtime o MSAL pede `{orgUrl}/.default`). Se mantiver SharePoint, Graph delegado (`Files.ReadWrite.All`/`Sites.ReadWrite.All`, **admin consent**).
  - **Motivo do gate:** o id de exemplo da Microsoft (51f81489-…) impede Conditional Access por app, consent governado e atribuição; é **não suportado em produção** e pode ser **restrito para WAM/broker**.

> **Achados de segurança a remediar (S1–S5):** ver Seção 10.

---

## 7. Estratégia de leitura dos dados do Project (Interop)

| Entidade | Fonte Interop | Notas |
|---|---|---|
| **Projeto** | `Application.ActiveProject` | Name, GUID, FileName, Start/Finish/StatusDate/CurrentDate, Calendar, Author/Manager/Company, Notes, custom fields |
| **Tarefas** | `Project.Tasks` (ignorar `null`) | UID, ID, Name, WBS, Outline, Summary/Milestone/Active/Manual, datas, Duration, Work/Actual/Remaining, %Complete/%Physical, Constraint, Deadline, Priority, Notes; **hierarquia via OutlineLevel + parent UID** |
| **Vínculos** ★ | `Task.TaskDependencies` (ou Predecessors/Successors) | Predecessor/Successor UID, **tipo (FS/SS/FF/SF)**, lag → `psa_pwa_tasklinks` |
| **Atribuições** ★ | `Task.Assignments` | AssignmentUID, TaskUID, ResourceUID, Units, Work/Actual/Remaining, Cost/ActualCost, Start/Finish, Delay, Notes |
| **Recursos** ★ | `Project.Resources` | UID, Name, Initials, Type, MaxUnits, rates, calendar |
| **Baselines** ★ | campos `Baseline0..10` de Task/Assignment/Project | **`BaselineNumber` (0–10)** identifica qual baseline → tabelas `*baselines` |
| **Time-phased** ★ | `Assignment.TimeScaleData(start,end,type,unit,count)` e `Task.TimeScaleData(...)` | tipos `pjAssignmentTimescaledWork`/`...ActualWork`/`...Cost`/etc. e variantes baseline; unidade `pjTimescaleDays`/`Weeks`/`Months` |

**Cuidados técnicos (corrigidos após revisão):**
- **`TimeScaleData` retorna valores como STRING em MINUTOS** (não horas) para trabalho. **Converter explicitamente** (minutos→horas quando aplicável); **`TimeScaleValue.Value` pode ser STRING VAZIA** (período sem dado) — tratar como `null`/`0` deliberadamente, nunca assumir `0`.
- **v1 fixa granularidades Dia/Semana/Mês com `count=1`**; o `count` (agrupamento) e o conjunto completo de `PjTimescaleUnit` ficam fora do escopo v1 (decisão de escopo, não defeito).
- **Custo de Interop:** cada acesso a propriedade COM é cross-process; `TimeScaleData` é especialmente caro → ler por atribuição/tarefa numa passada por granularidade, **em streaming**, para evitar OOM em planos grandes.
- **Estado do Project:** validar **aberto** e **salvo** (`ActiveProject`, `Project.Saved`).
- **Conversões:** reutilizar/expandir `PublishHelpers` (minutos/horas/dias, moeda) com testes unitários.

---

## 8. Estratégia de gravação no Dataverse

### 8.1 Anti-duplicidade (upsert) — corrigida para os limites reais do Dataverse

⚠️ **Restrição crítica:** Alternate Keys do Dataverse **não suportam colunas DateTime, Lookup, nem Multiline** — apenas **String, Whole Number, Decimal** (e poucos outros). Portanto **não** é possível chavear time-phased por `periodstart/periodend` (DateTime) nem por lookups.

**Estratégia adotada:**
1. **Entidades de dimensão estável** (projeto/tarefa/atribuição/recurso): Alternate Key em **String/Whole Number** com o GUID nativo do Project (`psa_pwa_*guid`).
2. **Time-phased / baseline time-phased** (alto volume): criar uma **coluna surrogate String** determinística, ex.:
   `psa_pwa_tpkey = "{taskOrAssignmentGuid}|{yyyymmdd}|{valueType}|{baselineNumber}"`
   e usar **essa coluna String como Alternate Key**. O período (`yyyymmdd`) também pode referenciar a dimensão **`psa_pwa_timeset`** (lookup para consulta), mas a **chave de upsert é a String surrogate**, não o lookup.
3. **Fallback configurável (query-then-write):** mantido para tabelas sem chave alternativa, com campos de chave **configuráveis pelo usuário** (conforme prompt).

> **Semântica do upsert:** Alt-key com `PATCH .../tabela(chave='x')` **cria-se-ausente**. Para *update-only* usar `If-Match: *`; para *insert-only*, `If-None-Match: *`. Alt-key **remove o GET extra** e é o padrão recomendado, mas **não é trava de concorrência** — tratar `412`/duplicidade.

### 8.2 Volume e performance — corrigida

- **`$batch` (`BatchService`):** agrupa `POST/PATCH` em *changesets*. **Reduz round-trips e dá atomicidade por changeset, mas NÃO reduz operações cobradas nem alivia 429** — cada operação conta individualmente nos *service protection limits*. **Limite rígido: 1000 operações por `$batch`**; usaremos **100/lote como teto configurável**.
- **`ThrottlingHandler` (obrigatório, independente do `$batch`):** `DelegatingHandler` que trata **429 e 503**, respeita **`Retry-After`** e aplica **backoff exponencial com jitter**; considera os limites de contagem/tempo-de-execução/concorrência do Dataverse.
- **Assíncrono + cancelável:** pipeline com `CancellationToken` ponta-a-ponta; **barra de progresso** por fase (Projeto → Tarefas → Links → Atribuições → Baselines → Time-phased → Upload), reaproveitando `PublishProgressForm`.
- **Idempotência + pruning:** reexecução converge ao mesmo estado; **pruning** de períodos órfãos no re-publish (relevante para o volume time-phased — ver R2/R11).

### 8.3 Fluxo de publicação

```
1. Validar projeto aberto        7. Ler atribuições ★          12. Ler time-phased ★
2. Validar projeto salvo         8. Ler recursos               13. Validar tipos
3. Validar URL Dataverse (S2)    9. Ler vínculos ★             14. Prévia/resumo (+estimador de volume)
4. Validar conexão              10. Ler baselines ★            15. Publicar ($batch + upsert + 429-safe)
5. Validar mapeamento           11. (TimeSet: garantir períodos) 16. Log (sucesso/erro/parcial, com redação)
6. Ler projeto e tarefas                                       17. Relatório final
```

---

## 9. Modelo de dados — schema `psa_pwa_*` (PWA replicado no Dataverse)

O destino é o schema **PWA** já existente no ambiente do cliente. **Não é necessário criar as tabelas** (elas já existem); o trabalho é **mapear** os objetos do Project para elas e **criar as Alternate Keys** de upsert.

> ⚠️ Os **nomes lógicos exatos das colunas** abaixo são os **nomes documentados do schema PWA**; precisam ser **confirmados via metadados** do ambiente (botão "Carregar metadados" / `EntityDefinitions`). O entregável #9 (mapeamento campo-a-campo) será finalizado após essa confirmação.

### 9.1 Tabelas-alvo e papel

| Tabela (logical) | Display | Papel | Origem Project |
|---|---|---|---|
| `psa_pwa_projects` | PWA_Projects | Projeto | `ActiveProject` |
| `psa_pwa_tasks` | PWA_Tasks | Tarefas (hierarquia) | `Project.Tasks` |
| `psa_pwa_tasklinks` | PWA_TaskLinks | Vínculos predecessora/sucessora (tipo+lag) | `Task` dependencies |
| `psa_pwa_assignments` | PWA_Assignments | Atribuições | `Task.Assignments` |
| `psa_pwa_resources` | PWA_Resources | Recursos | `Project.Resources` |
| `psa_pwa_timeset` | PWA_TimeSet | **Dimensão de tempo** (períodos/TimeByDay) | períodos gerados |
| `psa_pwa_tasktimephased` | PWA_TaskTimephased | Time-phased de **tarefa** | `Task.TimeScaleData` |
| `psa_pwa_assignmenttimephased` | PWA_AssignmentTimephased | Time-phased de **atribuição** | `Assignment.TimeScaleData` |
| `psa_pwa_projectbaselines` | PWA_ProjectBaselines | Baselines de projeto (0–10) | `Project` baselines |
| `psa_pwa_taskbaselines` | PWA_TaskBaselines | Baselines de tarefa (0–10) | `Task` baselines |
| `psa_pwa_assignmentbaselines` | PWA_AssignmentBaselines | Baselines de atribuição (0–10) | `Assignment` baselines |
| `psa_pwa_taskbaselinetimephased` | PWA_TaskBaselineTimephased | Time-phased de baseline de tarefa | `Task.TimeScaleData` (tipo baseline) |
| `psa_pwa_assignmentbaselinetimephased` | PWA_AssignmentBaselineTimephased | Time-phased de baseline de atribuição | `Assignment.TimeScaleData` (baseline) |

### 9.2 Relacionamentos e chaves de upsert (proposta)

```
projects (1)─┬─(N) tasks ──(N) assignments ──(N) assignmenttimephased ─┐
             │        │            └─(N) assignmentbaselines           │
             │        ├─(N) tasktimephased                             ├─▶ timeset (período)
             │        ├─(N) taskbaselines / taskbaselinetimephased ────┘
             │        └─(N) tasklinks (predecessora↔sucessora)
             └─(N) projectbaselines
```

| Tabela | Alternate Key proposta (somente String/Whole/Decimal) |
|---|---|
| `psa_pwa_projects` | `ProjectGuid` (String) |
| `psa_pwa_tasks` | `TaskGuid` (String) *(ou `ProjectGuid`+`TaskUID`)* |
| `psa_pwa_assignments` | `AssignmentGuid` (String) *(ou `ProjectGuid`+`AssignmentUID`)* |
| `psa_pwa_resources` | `ResourceGuid` (String) |
| `psa_pwa_tasklinks` | `ProjectGuid`+`PredTaskUID`+`SuccTaskUID` |
| `psa_pwa_timeset` | `PeriodKey` (String `yyyymmdd` ou `yyyymmdd_granularidade`) |
| `psa_pwa_tasktimephased` | **`tpkey` String** = `taskguid|yyyymmdd|valueType` |
| `psa_pwa_assignmenttimephased` | **`tpkey` String** = `assignmentguid|yyyymmdd|valueType` |
| `psa_pwa_*baselines` | `{parent}guid`+`BaselineNumber` (Whole) |
| `psa_pwa_*baselinetimephased` | **`tpkey` String** = `{parent}guid|yyyymmdd|valueType|baselineNumber` |

> **Baselines:** o campo **`BaselineNumber` (0–10)** resolve a fidelidade dos 10 baselines (em vez de colunas inline `Baseline1..10`). Cada baseline vira N linhas, uma por número.
> **TimeSet:** antes (ou durante) a publicação time-phased, garantir as linhas de período em `psa_pwa_timeset` (upsert por `PeriodKey`) e referenciá-las via lookup nas linhas time-phased.

### 9.3 Discrepância a resolver
O binário atual grava em **`psa_desktop_*`**; o destino informado é **`psa_pwa_*`**. Como os nomes de tabela são resolvidos por **Environment Variables**, o **retarget é majoritariamente configuração + reescrita dos conversores** (`ConvertXModelToPayload`/`ConvertToJObject`) e novos repositórios para as tabelas novas. **A confirmar:** publicar **somente** em `psa_pwa_*` (substituindo `psa_desktop_*`) ou manter ambos.

---

## 10. Riscos técnicos e achados de segurança

### 10.1 Riscos

| # | Risco | Impacto | Mitigação |
|---|---|---|---|
| R1 | **Código-fonte original indisponível** (só binários) | Alto | Confirmar acesso ao repositório; senão, reconstruir (Cenário B). **Estimativa A é condicional a R1**. |
| R2 | **Volume de time-phased** (planos grandes × diário × N atribuições) → milhões de linhas | Alto | Granularidade/período configuráveis (padrão **semana** ou mais grosso), `$batch`, streaming, **estimador de volume na prévia**, pruning |
| R3 | **Throttling 429** em cargas grandes | Médio | `ThrottlingHandler` + `Retry-After` + backoff (independe de `$batch`) |
| R4 | **Threading STA / continuações async em thread de pool** (`RPC_E_WRONG_THREAD`) | Alto | Ler COM→DTO na STA; nunca tocar COM após `await` em pool (Seção 3) |
| R5 | **Vazamento de objetos COM** em loops longos | Médio | Release reverso só de RCWs próprios; `FinalReleaseComObject`+GC; testes de longa duração |
| R6 | **Alternate Keys** com tipos não suportados (DateTime/lookup) | Alto | Chaves surrogate String (Seção 8.1); validar tipos antes de criar a chave |
| R7 | **Diferenças de schema** entre ambientes | Médio | MetadataService + mapeamento configurável + validação pré-publicação |
| R8 | **ClickOnce + cert self-signed em Root/LocalMachine** (confiança máquina-wide) | Médio | Preferir **cert de CA confiável**; avaliar store CurrentUser; Intune/GPO |
| R9 | **Custo de Interop**/UI travando | Médio | Rede assíncrona fora da UI; progresso marshalado; cancelamento |
| R10 | **Variação de Interop entre versões/bitness** (2016–2024, ARM64) | Médio | Matriz de testes; fixar Interop no Project 2016; validar ARM64 |
| R11 | **Storage medido do Dataverse / custo** pelo volume time-phased | Médio | Estimador na prévia; granularidade padrão grossa; retenção/pruning documentados |
| R12 | **Capacidade de API / janela de publicação** para planos enormes | Médio | Lotes, paralelismo controlado, publicação incremental/“apenas alterado” |

### 10.2 Achados de segurança (S)

| # | Achado | Ação |
|---|---|---|
| S1 | **Id de cliente de exemplo** (51f81489-…) | App Registration dedicado = **gate obrigatório** (Seção 6) |
| S2 | **Validação da URL do Dataverse ausente** (a URL alimenta o escopo OAuth — risco de token a endpoint hostil) | **Controle nomeado:** exigir **https** (rejeitar http, exceto loopback OAuth), **allowlist de host** (`*.crm*.dynamics.com` conforme nuvem), validar no salvar e antes de publicar, **antes** de montar o escopo |
| S3 | **Caminho confidencial com secret** (`AcquireTokenForClient` + `SharePointAppClientSecret`) contradiz "sem secret" | Auditar se algum secret é persistido; **eliminar/vault**; confirmar que Graph pode usar delegado + WAM. Não afirmar conformidade até validar no fonte |
| S4 | **Logs podem vazar token/secret** (DelegatingHandler/dumps) | **Nunca** logar `Authorization`, tokens, respostas MSAL, client_id/secret; **máscara central**; mesma redação na tabela de log; **teste** que falha se padrão de token aparecer no log |
| S5 | **HTTPS-only / não-elevação** apenas implícitos | Afirmar **HTTPS-only + TLS mínimo** (loopback http é a única exceção OAuth); afirmar que o add-in **não eleva privilégios**; rever cert install (CurrentUser/CA) |

---

## 11. Limitações conhecidas

- **Somente Project Desktop** (não Project for the Web, não `.mpp` sem o Project aberto) — por design e exigência do prompt.
- **VSTO exige .NET Framework + Windows** (sem Mac).
- **Time-phased é volumoso**; granularidade diária para o projeto inteiro pode ser impraticável → padrão semana/mês ou janela de período.
- **Permissões delegadas:** o usuário só publica o que pode no Dataverse.
- **Republicação** baseada em chave lógica; alteração manual de GUID/chave no Dataverse pode divergir.
- **v1 do time-phased:** Dia/Semana/Mês com `count=1`; conjunto completo de `PjTimescaleUnit`/agrupamentos fica para evolução.

---

## 12. Estimativa de esforço por módulo

> Dias-homem (dev sênior), faixa otimista–pessimista, **qualidade de produção**. **Inclui contingência implícita; a faixa headline NÃO deve ser ancorada no piso.**

### Cenário A — **Estender** o add-in (condicional a R1: fonte disponível, build limpo, testes passando) ✅

| Módulo | Esforço (d) |
|---|---:|
| Setup ambiente/fonte/build (x64+ARM64), baseline de testes | 3–5 |
| **Retarget `psa_desktop_*` → `psa_pwa_*`** (conversores + config + repositórios novos) | 4–7 |
| **AssignmentExtractor + publicador + repositório** | 4–6 |
| **TimePhasedExtractor + publicador** (tarefa+atribuição) — *extração correta / configurabilidade / performance-streaming-memória* | **10–16** |
| **TimeSet** (dimensão de período: geração + upsert + lookup) | 3–5 |
| **Baselines** (projeto/tarefa/atribuição + baseline time-phased, com `BaselineNumber`) | 5–8 |
| **TaskLinks** (vínculos discretos com tipo+lag) | 2–4 |
| **BatchService (`$batch`)** | 3–5 |
| **ThrottlingHandler (429/Retry-After/backoff)** | 2–3 |
| **UpsertService + Alternate Keys surrogate** (+ provisionamento das chaves) | 4–6 |
| **UI de mapeamento** (atribuições, time-phased, baselines) | 5–8 |
| **Task Pane lateral** ★ (status/última publicação) — *net-new* | 3–4 |
| **Progresso/cancelamento + estimador de volume** ponta-a-ponta | 3–4 |
| **Segurança** (App Reg dedicado, **token cache DPAPI net-new**, validação de URL S2, redação de logs S4, auditoria de secret S3) | 4–6 |
| **Testes** (unit + **integração contra sandbox Dataverse + injeção de falhas 429**) | 7–11 |
| **Documentação** (entregáveis #4–#11) | 6–9 |
| **Empacotamento/instalador + assinatura** | 3–4 |
| **Subtotal A** | **71–111 d** |
| **+ contingência 15–25%** (R1/volume/schema) | **~82–139 d** |

> A faixa anterior (44–68 d) da v1 estava **subestimada** (especialmente time-phased, testes de integração, segurança net-new e os módulos novos de baseline/tasklinks/timeset do schema PWA). A v2 reflete o escopo real.

### Cenário B — **Reconstruir** a fundação (se R1 = fonte indisponível)
Acrescentar ao A: fundação auth+DataverseClient+metadata+config segura (8–12), ribbon+task pane+forms base (6–9), project/task/resource extractors+repos+upsert (8–12), logging (2–3), e (opcional) check-in/out+SharePoint (8–14). **Total B ≈ 115–180 d** (com contingência).

---

## 13. Decisões pendentes — **validar antes de codificar**

1. **Fonte do código:** o repositório original do `ProjectAddIn` está acessível (Cenário A) ou reconstruímos (Cenário B)? *(O caminho `D:\Projetos\Nebert\addproject` no README é só a máquina de build do dev original.)*
2. **Schema-alvo:** confirmar publicar em **`psa_pwa_*`** (substituindo `psa_desktop_*`) — e fornecer/permitir **leitura dos metadados** (nomes lógicos exatos das colunas) para finalizar o mapeamento campo-a-campo (entregável #9).
3. **Tabelas "PWA …" (ícone de ramificação, sem prefixo) vs "PWA_… / `psa_pwa_…`"** na lista: são objetos distintos (dataflows/views?) ou duplicatas? Qual conjunto é o destino de gravação?
4. **Escopo do time-phased/baselines:** granularidades e tipos prioritários (ex.: Work/Cost por semana), quais baselines (0–10) publicar, e teto de volume.
5. **Alternate Keys:** há permissão para **criar as chaves alternativas** (incl. colunas surrogate String) nas tabelas `psa_pwa_*`?
6. **App Registration dedicado** no Entra ID (quem tem admin para consent) — substituindo o id de exemplo.
7. **Funcionalidades-bônus** (SharePoint, check-in/out, abrir-do-Dataverse): manter no escopo?
8. **Distribuição:** ClickOnce (atual) ou **MSI/Intune**? Certificado corporativo de assinatura disponível?

---

## 14. Entregáveis

| # | Entregável | Status |
|---|---|---|
| 1 | Código-fonte completo | condicional (Cenário A/B) |
| 2 | Solução Visual Studio | condicional |
| 3 | Instalador (ClickOnce/MSI) | firme |
| 4 | **Documento de arquitetura** (este) | **entregue (v2)** |
| 5 | Configuração do App Registration (Entra ID) | firme |
| 6 | Manual do usuário | firme |
| 7 | Manual de instalação | firme |
| 8 | Modelo de tabelas Dataverse | **dispensável** (schema `psa_pwa_*` já existe) — entregar **scripts de Alternate Keys** |
| 9 | Exemplo de mapeamento Project → Dataverse | firme (após confirmação de metadados — item 2) |
| 10 | Relatório de testes | firme |
| 11 | Guia de troubleshooting | firme |

---

> **Próximo passo:** validação desta proposta v2 (em especial a Seção 13). **A codificação não será iniciada antes da aprovação**, conforme o prompt.
