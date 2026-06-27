# Proposta Técnica — Add-in Microsoft Project Desktop → Microsoft Dataverse

**Produto:** Project Dataverse Publisher (alinhado ao produto existente **OnePlanner PPM**)
**Cliente:** ProjectSA / OnePlanner PPM
**Autor:** Claudio (especialista VSTO / Dataverse / M365)
**Data:** 2026-06-27
**Status:** 🟡 **Aguardando validação — não iniciar codificação antes da aprovação desta proposta**

---

## 0. Sumário executivo

O objetivo é permitir que usuários publiquem, a partir do **Microsoft Project Desktop**, o projeto aberto (projeto, tarefas, atribuições, recursos, **dados time-phased** e log de sincronização) diretamente em uma base **Microsoft Dataverse**, com **republicação sem duplicidade** (upsert).

> **Descoberta importante da análise das referências:** o material enviado (capturas de tela + pacote `ProjectAddIn.zip`) **não é apenas um exemplo de UI** — é um **add-in VSTO já existente, funcional e maduro (OnePlanner PPM / "Project Sync", ClickOnce v1.0.0.38)** que **já implementa ~80% deste escopo**. Portanto, a recomendação técnica central desta proposta **não é construir do zero**, e sim **estender o add-in existente**, adicionando os módulos faltantes (time-phased, atribuições como registros, `$batch`, resiliência a throttling 429) e reutilizando toda a fundação já comprovada (MSAL, DataverseService, repositórios, ribbon, mapeamento, logging, ClickOnce).

Esta decisão **reduz risco e esforço drasticamente** e é detalhada na Seção 2 (Análise da base existente) e na Seção 12 (Estimativa de esforço).

---

## 1. Como as referências foram analisadas

| Referência | Conteúdo | O que extraímos |
|---|---|---|
| `Doc1.docx` (3 imagens) | Screenshots do Project Professional | Ribbon real (`OnePlanner PPM`), diálogo de configuração com marca **oneplanner** apontando para `https://oneplannerppm-dev.crm2.dynamics.com/`, e tela de login Microsoft (MSAL account picker) |
| `ProjectAddIn.zip` | Pacote ClickOnce x64 + ARM64 (Release 2026-06-25) | Binários, `defaults.json`, `ProjectAddIn.dll.config`, `Install.ps1`, `README-PUBLISH.md`, certificado de assinatura |
| `ProjectAddIn.dll` (descompilado via metadados .NET) | 312 tipos, modelos, serviços, repositórios, forms | Arquitetura completa, nomes lógicos de tabelas/campos Dataverse, estratégia de auth, estratégia de upsert |

> Não havia **código-fonte** no pacote — apenas binários compilados. A arquitetura abaixo foi reconstruída por **engenharia reversa dos metadados** do assembly (nomes de tipos, métodos, campos e literais de string), o que é suficiente para a proposta, **mas o código-fonte original será necessário para a fase de implementação** (ver Seção 13, Decisões pendentes).

---

## 2. Análise da base existente (OnePlanner PPM) — o que já está pronto

A engenharia reversa do `ProjectAddIn.dll` revelou a seguinte arquitetura **já implementada**:

### 2.1 Camadas e componentes existentes

```
ProjectAddIn (VSTO, .NET Framework, ClickOnce)
├── RibbonADDIn                      → aba "OnePlanner PPM" com grupos:
│     grpConexao / grpProjeto / grpRecursos / grpAjuda
│     botões: Conectar, Publicar, Salvar Modelo, Sincronizar,
│             Carregar, Desvincular, Configurações,
│             Config. Projetos, Config. Tarefas, Sincronizar Dados, Ajuda
├── Services/
│     DataverseService              → cliente Web API v9.2 + MSAL (público)
│     DataverseMetadataService      → leitura de metadados (entidades/atributos)
│     ProjectServices / TaskService / ResourceService → extração + conversão
│     ProjectPublishingService      → orquestra Validar→Ler→Publicar
│     PublishHelpers                → conversões de data/decimal/bool/duração
│     SharePointService / SharePointProjectFileService → upload .mpp via Graph
│     ProjectCheckoutService / CheckoutOrchestrator / ProjectSessionManager
│                                     → check-in/check-out (controle de concorrência)
│     ProjectLoadingService         → baixar e abrir .mpp no Project
│     DiagnosticLogger / LogService → log local + log no Dataverse
├── Repository/
│     ProjectRepository / TaskRepository / ResourceRepository
│     TaskCustomFieldsRepository / LogRepository  (upsert por GUID)
├── Models/
│     PsaDesktopProject, PsaDesktopTasks, Psa_DesktopTasksCustomFields,
│     PsaDesktopResources, PsaDesktopLog, DataVerseUsers, ...
└── Forms/
      ConnectDataverseForm, ProjectPsaConfigurationForm,
      ProjectFieldMappingForm, TaskFieldMappingForm,
      ProjectsListForm(New), PublishProgressForm,
      FormSincronizarRecursos, CheckInDialogForm
```

### 2.2 Tabelas Dataverse já em uso (nomes lógicos reais)

| Conceito | Tabela (collection) | Modelo .NET |
|---|---|---|
| Projeto | `psa_desktop_projectses` | `PsaDesktopProject` |
| Tarefa | `psa_desktop_taskses` | `PsaDesktopTasks` |
| Campos personalizados de tarefa | `psa_desktop_tasks_custonfieldses` | `Psa_DesktopTasksCustomFields` |
| Recurso | `psa_desktop_resourceses` | `PsaDesktopResources` |
| Log | (resolvido por *Environment Variable*) | `PsaDesktopLog` |

Os nomes de tabela são resolvidos em runtime a partir de **Environment Variables do Dataverse** (`environmentvariabledefinitions` / `environmentvariablevalues`), com *fallback* para `defaults.json` / `app.config`. O modelo de projeto e tarefa já contempla **baselines 1–10**, custos/trabalho/duração com variâncias, percentuais e hierarquia (`psa_parenttaskguid`, `psa_outlinelevel`, `psa_outlinenumber`).

### 2.3 Estratégias já adotadas (confirmadas no binário)

- **Autenticação:** MSAL.NET, *public client* (sem secret), `client_id = 51f81489-12ee-4a9e-aaae-a2591f45987d`, `redirect_uri = http://localhost`, escopo dinâmico `{orgUrl}/.default`, fluxo interativo. SharePoint via Microsoft Graph (`https://graph.microsoft.com/.default`).
- **Web API:** `/api/data/v9.2/`, headers OData corretos (`OData-MaxVersion`, `OData-Version`, `Prefer: odata.include-annotations="*"`), uso de `@odata.bind` para lookups.
- **Upsert (anti-duplicidade):** **query-then-write** — busca por GUID (`psa_projectguid`/`psa_taskguid`/`psa_resourceguid`) e então `Create` ou `Update`. **Não usa Alternate Keys nem `Upsert` nativo.**
- **Metadados:** `EntityDefinitions` + `Attributes` (lista entidades, atributos, tipos, primary name/id).
- **Distribuição:** ClickOnce (`setup.exe` + `.vsto` + manifests), assinatura por certificado *self-signed*, `Install.ps1` instala o `.cer` em *Root/LocalMachine* e roda o setup. Builds x64 e ARM64.

### 2.4 Funcionalidades existentes **além** do escopo deste prompt (bônus a preservar)

- Armazenamento do arquivo `.mpp` no **SharePoint** (via Graph, upload em chunks).
- **Check-in / check-out** com controle de concorrência e recuperação de *checkouts órfãos*.
- **Abrir projeto do Dataverse** de volta no Project (round-trip), lista de projetos e modelos.
- **Salvar como Modelo/Template**.
- **Mapeamento recurso ↔ usuário Dataverse** (FormSincronizarRecursos).
- **Log no Dataverse** além do log local.

### 2.5 Gap analysis — o que **falta** para atender 100% do prompt

| # | Requisito do prompt | Status na base atual | Ação |
|---|---|---|---|
| 1 | **Dados time-phased** (Work/Cost/etc. por dia/semana/mês) | ❌ Ausente | **Construir** (módulo novo) |
| 2 | **Atribuições como registros discretos** (units, work, cost, start/finish por recurso×tarefa) | ❌ Ausente (hoje só `psa_resourcenames` em texto na tarefa + sync de recursos) | **Construir** (módulo novo) |
| 3 | **`$batch`** na Web API (lotes) | ❌ Ausente (gravação registro-a-registro) | **Construir** (BatchService) |
| 4 | **Tratamento 429 / `Retry-After` / backoff exponencial** | ⚠️ Não evidenciado | **Construir** (DelegatingHandler resiliente) |
| 5 | **Alternate Keys** para upsert | ⚠️ Usa query-then-write | **Opcional**: endurecer com Alternate Keys |
| 6 | **UI de mapeamento de atribuições e time-phased** | ❌ Ausente (só projeto e tarefa) | **Construir** (2 telas novas) |
| 7 | **Cancelamento + barra de progresso para volumes grandes** | ⚠️ Parcial (PublishProgressForm existe) | **Estender** com `CancellationToken` ponta-a-ponta |
| 8 | Documentação completa (arquitetura, app reg, manuais, troubleshooting, modelo de tabelas, testes) | ⚠️ Parcial | **Produzir** entregáveis |

---

## 3. Arquitetura escolhida

**Decisão:** **VSTO Add-in para Microsoft Project Desktop, em C#/.NET Framework**, estendendo a solução `ProjectAddIn` existente (arquitetura em camadas já estabelecida). A abordagem **Office.js / task pane não é adotada como arquitetura principal**, pois o Project não possui API JavaScript específica — apenas as Common APIs do Office, insuficientes para acessar tarefas, atribuições e **time-phased data**. O acesso profundo exige **COM Interop (`Microsoft.Office.Interop.MSProject`)**, viável apenas em VSTO/COM Add-in desktop.

```
┌──────────────────────────────────────────────────────────────────┐
│  Microsoft Project Desktop (COM Server)                            │
│  └── Microsoft.Office.Interop.MSProject (Application/Project/Task/ │
│      Assignment/Resource/TimeScaleData)                            │
└───────────────▲───────────────────────────────────────────────────┘
                │ COM Interop (STA / thread da UI do Project)
┌───────────────┴───────────────────────────────────────────────────┐
│  ProjectAddIn (VSTO, .NET Framework 4.7.2/4.8)                     │
│                                                                    │
│  ┌── AddIn ──────────────┐  ┌── ProjectReader ─────────────────┐  │
│  │ ThisAddIn             │  │ ProjectExtractor                 │  │
│  │ RibbonADDIn           │  │ TaskExtractor                    │  │
│  │ TaskPane (lateral)    │  │ AssignmentExtractor      ★ NOVO   │  │
│  │ Forms/UI              │  │ TimePhasedExtractor      ★ NOVO   │  │
│  └───────────────────────┘  │ ResourceExtractor                │  │
│                             └──────────────────────────────────┘  │
│  ┌── Mapping ────────────┐  ┌── Dataverse ─────────────────────┐  │
│  │ MappingProfile        │  │ DataverseClient (Web API v9.2)   │  │
│  │ FieldMapping          │  │ MetadataService                  │  │
│  │ MappingValidator      │  │ UpsertService (Alt.Keys/qry-write)│ │
│  │ + Assignment/TimePh.★ │  │ BatchService ($batch)    ★ NOVO   │  │
│  └───────────────────────┘  │ ThrottlingHandler(429)   ★ NOVO   │  │
│                             └──────────────────────────────────┘  │
│  ┌── Authentication ─────┐  ┌── Configuration ─────────────────┐  │
│  │ MsalAuthService       │  │ ConnectionSettings               │  │
│  │ TokenCacheService     │  │ SecureSettingsStore (DPAPI)      │  │
│  └───────────────────────┘  └──────────────────────────────────┘  │
│  ┌── Logging ────────────┐                                         │
│  │ LogService / SyncLog  │  (local %AppData% + Dataverse)          │
│  └───────────────────────┘                                         │
└───────────────▲───────────────────────────────────────────────────┘
                │ HTTPS (OAuth Bearer)
┌───────────────┴───────────────────────────────────────────────────┐
│  Microsoft Dataverse  (Web API /api/data/v9.2)                    │
│  Projetos · Tarefas · Atribuições★ · Recursos · TimePhased★ · Logs │
└────────────────────────────────────────────────────────────────────┘
                ★ = entregas novas desta proposta
```

**Princípios:**
- **COM na thread correta:** toda leitura via Interop ocorre na STA do Project; o trabalho de rede (Dataverse) roda assíncrono (`async/await`) fora da thread da UI, com *marshalling* de progresso de volta à UI.
- **Liberação determinística de COM:** `Marshal.ReleaseComObject` / padrão de descarte para evitar vazamento de instâncias do Project (risco clássico de Interop).
- **Camadas desacopladas:** Reader (Interop) → Mapping → Dataverse (Web API). Nenhuma chamada COM dentro da camada de rede.

---

## 4. Tecnologias utilizadas

| Camada | Tecnologia | Observação |
|---|---|---|
| Add-in | **VSTO Add-in (C#)**, modelo oficial "VSTO Add-in for Project" | Visual Studio 2022 + *Office/SharePoint development workload* |
| Runtime | **.NET Framework 4.7.2 / 4.8** | Exigência do VSTO Runtime (não há VSTO em .NET Core/5+) |
| Interop | `Microsoft.Office.Interop.MSProject` | Acesso a Project/Task/Assignment/Resource/`TimeScaleData` |
| UI | Ribbon XML/Designer + **Custom Task Pane (WinForms)** + diálogos WinForms | Reaproveita ribbon existente |
| Auth | **MSAL.NET** (`Microsoft.Identity.Client`) + extensão de cache | *Public client*, fluxo interativo, token cache criptografado |
| HTTP | `HttpClient` + `DelegatingHandler` (resiliência) + **Newtonsoft.Json** | Já presentes no projeto |
| Dataverse | **Web API OData v4 / `/api/data/v9.2`** | Metadata, CRUD, `$batch`, Alternate Keys |
| Armazenamento seguro | **DPAPI** (`ProtectedData`) e/ou **Windows Credential Manager** | Config sensível nunca em texto puro |
| Logging | Serilog *ou* logger próprio (`DiagnosticLogger` existente) | `%AppData%\ProjectDataversePublisher\Logs` + tabela de log |
| Testes | **xUnit/NUnit** + **Moq** | UnitTests + IntegrationTests |
| Distribuição | **ClickOnce** (atual) com opção de **MSI/Intune** | Assinatura de código (recomendado certificado de CA confiável) |

---

## 5. Versões suportadas do Microsoft Project Desktop

| Item | Suporte |
|---|---|
| **Edições** | Project **Professional** e **Project Standard** desktop (Project Online Desktop Client / Microsoft 365). O recurso de check-in/checkout e abrir-do-Dataverse independe de Project Server. |
| **Versões** | Project **2016 / 2019 / 2021 / 2024** e **Microsoft 365 (clique-para-executar)** |
| **Bitness** | **64 bits** (recomendado/testado) e **ARM64** (já há build dedicado). 32 bits sob demanda. |
| **SO** | Windows 10 21H2+ / Windows 11 |
| **Office** | Apenas Office **desktop** instalado localmente. Não há suporte a Project para a Web nem a `.mpp` "offline" sem o Project aberto (requisito do prompt respeitado). |
| **Pré-requisitos** | .NET Framework 4.7.2+, **VSTO Runtime**, **PIA/Interop** do Project, VC++ redistributable conforme MSAL. |

---

## 6. Estratégia de autenticação

```
Usuário → [Login Microsoft] → MSAL.NET (public client, PKCE)
        → AcquireTokenInteractive(scope = {DataverseUrl}/.default)
        → Token Bearer → Dataverse Web API (em nome do usuário, permissões delegadas)
        → AcquireTokenSilent (renovação via cache); fallback interativo
```

- **MSAL.NET public client** (desktop) — **sem client secret** embarcado (conforme regra de segurança).
- **Fluxo interativo** com **PKCE**; broker WAM (Web Account Manager) quando disponível para SSO com a conta do Windows (visto no screenshot: "Conectado ao Windows").
- **Escopo Dataverse:** `https://{ambiente}.crm.dynamics.com/.default` (delegado — respeita as permissões do usuário logado no Dataverse).
- **Token cache seguro:** `Microsoft.Identity.Client.Extensions.Msal` com proteção **DPAPI** (por usuário/máquina). **Nunca** persistir token em texto puro.
- **App Registration (Entra ID):** recomenda-se **registrar um app dedicado da organização** (Client ID próprio), com:
  - Plataforma *Mobile and desktop applications*, redirect `http://localhost` (loopback) e/ou `https://login.microsoftonline.com/common/oauth2/nativeclient`;
  - Permissão delegada **Dynamics CRM → `user_impersonation`** (e Graph `Files.ReadWrite.All`/`Sites.ReadWrite.All` se mantiver o SharePoint);
  - "Allow public client flows" = **Yes**.

> ⚠️ **Achado de segurança a corrigir:** o binário atual usa o **Client ID público de exemplo da Microsoft** (`51f81489-12ee-4a9e-aaae-a2591f45987d`). Funciona, mas **não é recomendado para produção** — não permite *consent* governado, *Conditional Access* específico, nem rastreabilidade. **Recomendação:** criar App Registration próprio (detalhado no entregável "Configuração do App Registration").

---

## 7. Estratégia de leitura dos dados do Project (Interop)

| Entidade | Fonte Interop | Observações de leitura |
|---|---|---|
| **Projeto** | `Application.ActiveProject` | Name, GUID (gerar/persistir se ausente), FileName (full path), Start/Finish/StatusDate/CurrentDate, Calendar, Author/Manager/Company, Notes, custom fields de projeto |
| **Tarefas** | `Project.Tasks` (ignorar `null` em linhas vazias) | UniqueID, ID, Name, WBS, OutlineNumber/Level, Summary/Milestone/Active, Start/Finish, Duration, Work/Actual/Remaining, %Complete/%Physical, Constraint, Deadline, Priority, Notes, Predecessors/Successors, **hierarquia via OutlineLevel + parent UID** |
| **Atribuições** ★ | `Task.Assignments` | AssignmentUniqueID, TaskUniqueID, ResourceUniqueID, ResourceName/Initials, Units, Work/Actual/Remaining, Cost/ActualCost, Start/Finish, Delay, Notes |
| **Recursos** ★ | `Project.Resources` | UID, Name, Initials, Type, MaxUnits, rates, calendar (já parcialmente implementado) |
| **Time-phased** ★ | `Assignment.TimeScaleData(start, end, type, unit, count)` e/ou `Task.TimeScaleData` | Tipos: `pjAssignmentTimescaledWork`, `...ActualWork`, `...Cost`, `...BaselineWork`, etc. Unidade: `pjTimescaleDays`/`Weeks`/`Months`. Itera períodos do `TimeScaleValues` |

**Cuidados técnicos:**
- **Performance de Interop:** cada acesso a propriedade COM é uma chamada cross-process. Para projetos grandes, **minimizar acessos** (ler em blocos, evitar repetir). `TimeScaleData` é especialmente custoso → ler por atribuição/tarefa em uma passada por granularidade.
- **Estado do Project:** validar projeto **aberto** e **salvo** (`Application.ActiveProject`, `Project.Saved`). Desabilitar recálculo durante leitura intensa se necessário e restaurar depois.
- **Datas/durações:** Project usa minutos/“units”; converter com helpers (já existe `PublishHelpers.ParseDurationToMinutes`, `FormatMinutes`).
- **GUID estável:** usar GUID nativo do Project quando disponível; caso ausente, gerar e persistir (a base já faz `ExtractOrGenerateProjectGuid`/`ExtractOrGenerateTaskGuid`).

---

## 8. Estratégia de gravação no Dataverse

### 8.1 Anti-duplicidade (upsert)

Duas estratégias, selecionáveis por tabela:

1. **Alternate Keys (preferencial):** definir chave alternativa na tabela (ex.: `psa_projectguid`; `psa_projectguid+psa_taskguid`; chave composta para time-phased: `projeto+tarefa+atribuição+periodstart+periodend+tipo`). Permite `PATCH .../tabela(chave1='x',chave2='y')` com `Upsert` atômico — **elimina a corrida query-then-write**.
2. **Query-then-write (fallback — modo atual):** `GET ?$filter=` por chave lógica e então `POST`/`PATCH`. Mantido para tabelas sem Alternate Key, com campos de chave **configuráveis pelo usuário** (conforme pede o prompt).

### 8.2 Volume e performance

- **`$batch`** (`BatchService`): agrupar `POST/PATCH` em *changesets* (ex.: 100 ops/lote) — reduz round-trips drasticamente em projetos grandes.
- **Resiliência a throttling (`ThrottlingHandler`):** `DelegatingHandler` que trata **HTTP 429** e **503**, respeita o header **`Retry-After`** e aplica **backoff exponencial com jitter**; trata também o limite de execução combinada do Dataverse.
- **Assíncrono + cancelável:** todo o pipeline aceita `CancellationToken`; **barra de progresso** por fase (Projeto → Tarefas → Atribuições → Time-phased → Upload) reaproveitando `PublishProgressForm`.
- **Idempotência:** reexecução converge ao mesmo estado (upsert), com *pruning* opcional de registros órfãos (já há `PruneDataverseTasksAsync`).

### 8.3 Fluxo de publicação (conforme prompt)

```
1. Validar projeto aberto       7. Ler atribuições ★
2. Validar projeto salvo        8. Ler time-phased ★
3. Validar conexão Dataverse    9. Validar tipos de dados
4. Validar mapeamento           10. Prévia/resumo
5. Ler projeto                  11. Publicar ($batch + upsert + 429-safe)
6. Ler tarefas                  12. Registrar log (sucesso/erro/parcial)
                                13. Relatório final ao usuário
```

---

## 9. Modelo de dados sugerido (Dataverse)

Reaproveita as tabelas existentes e adiciona **duas novas** (atribuições e time-phased). Prefixo de publisher `psa_` mantido por consistência.

### 9.1 Tabelas existentes (manter)
- `psa_desktop_projectses` — Projeto (com baselines 1–10, custos/trabalho/duração, %)
- `psa_desktop_taskses` — Tarefa (hierarquia, baselines, flags)
- `psa_desktop_tasks_custonfieldses` — Campos personalizados de tarefa (Text1-30, Number1-20, Cost1-10, Date1-10, Duration1-10, Flag1-20, Start/Finish1-10)
- `psa_desktop_resourceses` — Recurso
- Tabela de log (`PsaDesktopLog`)

### 9.2 Tabela nova — **Atribuições** (`psa_desktop_assignments`) ★
| Campo lógico | Tipo | Origem Project |
|---|---|---|
| `psa_assignmentguid` / `psa_assignmentuniqueid` | Text/Whole | Assignment.UniqueID |
| `psa_desktop_project` (lookup) | Lookup → projeto | via @odata.bind |
| `psa_desktop_task` (lookup) | Lookup → tarefa | via @odata.bind |
| `psa_taskuniqueid` | Whole | Assignment.TaskUniqueID |
| `psa_resourceuniqueid` / `psa_resourcename` / `psa_resourceinitials` | Whole/Text | Resource |
| `psa_units` | Decimal | Assignment.Units |
| `psa_work` / `psa_actualwork` / `psa_remainingwork` (minutos) | Decimal | |
| `psa_cost` / `psa_actualcost` | Currency/Decimal | |
| `psa_start` / `psa_finish` | DateTime | |
| `psa_assignmentdelay` | Decimal | |
| `psa_notes` | Multiline | |

**Alternate Key sugerida:** `psa_projectguid + psa_assignmentuniqueid`.

### 9.3 Tabela nova — **Time-phased** (`psa_desktop_timephased`) ★
| Campo lógico | Tipo | Origem |
|---|---|---|
| `psa_desktop_project` (lookup) | Lookup | |
| `psa_desktop_task` (lookup) | Lookup | |
| `psa_desktop_assignment` (lookup, opcional) | Lookup | |
| `psa_resourceuniqueid` (opcional) | Whole | |
| `psa_periodstart` / `psa_periodend` | DateTime | TimeScaleValue.Start/End |
| `psa_granularity` | Choice (Dia/Semana/Mês) | configuração |
| `psa_valuetype` | Choice (Work/ActualWork/RemainingWork/Cost/ActualCost/BaselineWork/BaselineCost/…) | configuração |
| `psa_value` | Decimal | TimeScaleValue.Value |
| `psa_unit` | Text (h / R$ / …) | |
| `psa_publishedon` | DateTime | data/hora da publicação |

**Alternate Key sugerida (composta):** `psa_projectguid + psa_taskuniqueid + psa_assignmentuniqueid + psa_periodstart + psa_periodend + psa_valuetype + psa_granularity`.

> Será entregue um **script/solução de provisionamento** (CSV/Power Platform CLI ou solução gerenciada) para clientes que **não** possuam essas tabelas (entregável #8).

---

## 10. Riscos técnicos

| # | Risco | Impacto | Mitigação |
|---|---|---|---|
| R1 | **Código-fonte original indisponível** (só binários) | Alto — bloqueia "estender" | Obter o repositório (`D:\Projetos\Nebert\addproject`). Se indisponível, reconstruir a fundação a partir desta engenharia reversa (custo maior — ver Seção 12, cenário B) |
| R2 | **Volume de `TimeScaleData`** (projeto grande × granularidade diária × N atribuições) gera milhões de registros | Alto | Granularidade/período configuráveis, `$batch`, paginação, processamento incremental, alerta de volume na prévia |
| R3 | **Throttling 429** do Dataverse em cargas grandes | Médio | `ThrottlingHandler` com `Retry-After` + backoff (entrega desta proposta) |
| R4 | **Vazamento de objetos COM** / instabilidade do Project | Médio | Padrão de release determinístico, evitar duplo-dot em COM, testes de longa duração |
| R5 | **Client ID de exemplo** em produção | Médio (segurança/governança) | App Registration dedicado (Seção 6) |
| R6 | **Diferenças de schema** entre ambientes do cliente | Médio | MetadataService + mapeamento configurável + validação pré-publicação |
| R7 | **ClickOnce + certificado self-signed** exige confiança manual | Baixo/Médio | Certificado de CA confiável ou distribuição via Intune/GPO |
| R8 | **STA/threading** (UI do Project travando em chamadas longas) | Médio | Rede assíncrona fora da UI thread; progresso marshalado; cancelamento |
| R9 | **Conversões de unidade** (minutos/horas/dias, moeda) divergentes | Médio | Reuso/expansão de `PublishHelpers` + testes unitários de conversão |

---

## 11. Limitações conhecidas

- **Somente Project Desktop** (não Project for the Web / não leitura de `.mpp` sem o Project aberto) — por design e por exigência do prompt.
- **VSTO exige .NET Framework** (não .NET 5+/Core) e **Windows** — sem suporte a Mac.
- **Time-phased** é inerentemente volumoso; granularidade diária para o projeto inteiro pode ser impraticável — recomenda-se semana/mês ou janela de período.
- **Permissões delegadas:** o usuário só publica o que suas permissões no Dataverse permitem (por design de segurança).
- **Atribuições materiais/custo** seguem o modelo do Project (unidades vs. trabalho) — campos não aplicáveis ficam nulos.
- **Republicação** baseada em chave lógica: se o usuário alterar o GUID/chave manualmente no Dataverse, pode haver divergência.

---

## 12. Estimativa de esforço por módulo

> Unidade: dias-homem (dev sênior). Faixa = otimista–pessimista. Dois cenários conforme R1.

### Cenário A — **Estender** o add-in existente (fonte disponível) ✅ recomendado

| Módulo | Esforço (d) | Notas |
|---|---:|---|
| Setup do ambiente, build, fonte, baseline de testes | 2–4 | VS2022, restaurar solução, validar build x64/ARM64 |
| **AssignmentExtractor + modelo + repositório** | 4–6 | nova entidade, leitura `Task.Assignments` |
| **TimePhasedExtractor + modelo + repositório** | 6–9 | `TimeScaleData`, granularidade, período, tipos |
| **BatchService (`$batch`)** | 3–5 | changesets, integração ao pipeline |
| **ThrottlingHandler (429/Retry-After/backoff)** | 2–3 | DelegatingHandler + testes |
| **UpsertService com Alternate Keys** | 3–4 | + provisionamento de chaves |
| **UI de mapeamento (atribuições + time-phased)** | 4–6 | 2 telas, reuso do padrão atual |
| **Task Pane lateral** (status/última publicação) | 2–3 | requisito do prompt |
| **Progresso/cancelamento ponta-a-ponta** | 2–3 | estender PublishProgressForm |
| **Segurança:** App Registration dedicado + token cache DPAPI + auditoria de segredos | 2–3 | |
| **Provisionamento de tabelas Dataverse** (solução/CSV) | 2–4 | entregável #8 |
| **Testes (unit + integração)** | 5–8 | conversões, upsert, batch, throttling |
| **Documentação** (arquitetura, app reg, manuais, troubleshooting, mapeamento, testes) | 5–7 | entregáveis #4–#11 |
| **Empacotamento/instalador + assinatura** | 2–3 | ClickOnce/MSI/Intune |
| **Subtotal A** | **44–68 d** | ~9–14 semanas (1 dev) |

### Cenário B — **Reconstruir** a fundação (fonte indisponível)
Acrescentar ao Cenário A a reconstrução de: DataverseService/MSAL, repositórios, ribbon, forms de conexão/config/mapeamento, projeto/tarefa/recurso, logging, checkout, SharePoint (se mantido).

| Item adicional | Esforço (d) |
|---|---:|
| Fundação (auth + DataverseClient + metadata + config segura) | 8–12 |
| Ribbon + Task Pane + forms base | 6–9 |
| Project/Task/Resource extractors + repositórios + upsert | 8–12 |
| Logging local + Dataverse | 2–3 |
| (Opcional) Check-in/out + SharePoint round-trip | 8–14 |
| **Subtotal adicional B** | **+32–50 d** |
| **Total B** | **76–118 d** |

---

## 13. Decisões pendentes — **a validar antes de iniciar a codificação**

1. **Fonte do código:** o repositório original do `ProjectAddIn` (OnePlanner PPM) está disponível para estender (Cenário A) ou devemos reconstruir (Cenário B)?
2. **Nome do produto:** manter **"OnePlanner PPM"** (marca existente) ou usar **"Project Dataverse Publisher"** do prompt?
3. **Ambiente Dataverse alvo** e **tabelas:** usar as `psa_desktop_*` existentes ou criar/ajustar tabelas? Há permissão para criar as 2 novas tabelas (atribuições, time-phased) e Alternate Keys?
4. **App Registration:** podemos criar um **app dedicado no Entra ID** (substituindo o client id de exemplo)? Quem tem o papel de admin para *consent*?
5. **Escopo do time-phased:** granularidades e tipos prioritários (ex.: Work/Cost por semana) e política de volume máximo.
6. **Manter funcionalidades bônus** (SharePoint, check-in/out, abrir-do-Dataverse) no novo escopo?
7. **Distribuição:** ClickOnce (atual) ou migrar para **MSI/Intune**? Certificado de assinatura corporativo disponível?

---

## 14. Entregáveis (conforme prompt)

1. Código-fonte completo · 2. Solução Visual Studio · 3. Instalador · 4. **Este documento** (arquitetura) · 5. Doc de App Registration (Entra ID) · 6. Manual do usuário · 7. Manual de instalação · 8. Modelo de tabelas Dataverse · 9. Exemplo de mapeamento Project→Dataverse · 10. Relatório de testes · 11. Guia de troubleshooting.

---

> **Próximo passo:** validação desta proposta (especialmente Seção 13). **Não será iniciada a codificação** antes da aprovação, conforme exigido no prompt.
