# T3Lab Lite

pyRevit extension for **Revit 2022–2027** (CPython 3): faster sheets, views, exports, families and rebar, plus AI that works in the model.

[What's new](CHANGELOG.md) · [All features](docs/features.md) · [AI tools](docs/ai-tools.md) · [Privacy](docs/PRIVACY.md)

---

## The ribbon

```mermaid
flowchart LR
  T(["T3Lab tab"])
  T --> S["<b>Support</b><br/>T3Lab Assistant · Settings<br/>Cloud Links · PDF Markup"]
  T --> F["<b>Standards & Families</b><br/>Model Auditor · ManaStyles<br/>ManaWorkset · ManaLoca<br/>ManaGroup · BatchLink<br/>ManaFami · FamiGen<br/>Family Transfer"]
  T --> M["<b>Model & Datum</b><br/>CAD to Elements<br/>Point Cloud to Model<br/>View Sync · Finish Floors<br/>Tile Layout · Auto Join"]
  T --> RB["<b>Rebar & Assembly</b><br/>Cast Unit · Clone Drawing<br/>Rebar Check · BVBS Export<br/>Rebar Wizard"]
  T --> A["<b>Annotation & Data</b><br/>ManaDWG · ManaSelect<br/>ManaAnno · ManaSched<br/>ManaPara · Make Pattern<br/>Auto Dimension<br/>IFC-SG Suite"]
  T --> V["<b>Views & Sheets</b><br/>SheetGen · PDF Import<br/>BatchOut<br/>ManaViews · View Template Transfer · ManaSheets"]
```

Long batches (BatchOut, Model Auditor, ManaSheets, FamiGen …) show progress with **Pause** and **Stop**.

## AI in Revit

```mermaid
flowchart LR
  subgraph apps["Your AI app"]
    CD["Claude Desktop"]
    CC["Claude Code"]
    CX["ChatGPT (Codex)"]
    AG["Antigravity"]
  end
  apps -- "MCP" --> B["T3Lab bridge<br/>(connected by itself)"]
  B -- "127.0.0.1 only" --> SV["T3Lab server<br/>in Revit"]
  AS["T3Lab Assistant<br/>dock pane, VI / EN"] <--> LLM["Claude · OpenAI · Gemini<br/>DeepSeek · Ollama …"]
  SV --> TL["Revit tools"]
  AS --> TL
  TL --> RM[("Your model")]
  TL -.-> CUR["Agent Cursors<br/>live view of each AI"]
```

- **Assistant**: ask or command in Vietnamese or English. Tool calls appear as a **Steps 3 / 5** progress card.
- **AI apps**: MCP Control (Support ▸ Settings) connects Claude, ChatGPT and Antigravity to Revit, AutoCAD, Civil 3D, SketchUp, Archicad and Tekla Structures.

## Every model change is checked

```mermaid
sequenceDiagram
  participant AI as AI app / Assistant
  participant T as T3Lab
  participant R as Revit
  AI->>T: change the model
  T->>T: preview first (dry run)
  T->>R: destructive? ask you in Revit
  R-->>T: you click OK
  T->>R: run as one undoable step
  alt Revit error
    R-->>T: rolled back, nothing changed
  else done
    T->>R: read the model back
    T-->>AI: what Revit really shows
  end
```

Read-only mode blocks every change. Settings: MCP Control ▸ Advanced.

## Install and update

```mermaid
flowchart TD
  I["Install pyRevit"] --> X["pyRevit ▸ Extensions<br/>T3Lab Lite ▸ Install"] --> RS["Start Revit"]
  RS --> W{"First start<br/>this week?"}
  W -- no --> OK["Work"]
  W -- yes --> GH["Check GitHub<br/>in the background"]
  GH -- "git install" --> GP["git pull --ff-only"]
  GH -- "zip install" --> ZP["download and copy over"]
  GP --> RR["Restart Revit<br/>to load the new version"]
  ZP --> RR
```

- **Restart Revit** after an update. Don't use pyRevit ▸ Reload: on Revit 2025+ it stops every T3Lab tool until Revit restarts.
- **Check Update** (Support ▸ Settings) updates on demand.
- Settings and logs are in `%APPDATA%\T3LabAI`.

## Requirements

| | |
|---|---|
| Revit | 2022 – 2027, Windows |
| pyRevit | 6.5.5 or later (FamiGen Studio: 7.0+, its chat 7.1+) |
| AI apps | Python 3 is needed; T3Lab installs a private copy if none is found |

© T3Lab · [LICENSE](LICENSE)
