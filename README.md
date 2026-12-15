# foundry-graph-tool-sample

Microsoft Foundry の **Prompt Agent（Function Calling）** と **Azure Container Apps（Python 3.13 / FastAPI + チャット UI）** を組み合わせて、**Microsoft Graph API**（全 6 領域・11 委任権限）を呼び出すサンプルアプリケーションです。

---

## 1. アプリの概要

- **言語・ランタイム**: Python 3.13 / FastAPI / Uvicorn
- **エージェント構成**: Microsoft Foundry Prompt Agent（`azure-ai-projects` SDK + OpenAI Responses API を直接利用。LangChain / Agent Framework 等のフレームワーク非使用）
- **ツール実行方式**: Function Calling（Foundry には関数スキーマのみ登録し、実際の Microsoft Graph API 呼び出しとデータ整形は Container Apps 側の Python コードで実行）
- **Web チャット UI**: ブラウザから Entra ID サインインし、チャット応答とあわせて **「どのツールがどんな引数で呼ばれ、何が返ったか（`call_id` 含む）」** を折りたたみ表示で可視化
- **LLM 向けデータ整形**: Graph API の生 JSON をそのまま渡さず、Python 側で期間外データの除外・HTML タグ除去・不要フィールド削減・文字数トリミングを行ってから Foundry へ返却

---

## 2. Azure リソース構成

```mermaid
flowchart TB
    User["利用者ブラウザ"]

    subgraph Entra["Microsoft Entra ID"]
        AppReg["アプリ登録<br/>(Web / Authorization Code Flow)<br/>Graph 委任権限 × 11 + 管理者同意"]
    end

    subgraph RG_App["Azure リソースグループ (アプリ基盤)"]
        ACR["Azure Container Registry<br/>(コンテナイメージ)"]
        LAW["Log Analytics Workspace<br/>(ログ基盤)"]
        subgraph CAE["Container Apps Environment"]
            ACA["Azure Container Apps<br/>(FastAPI + チャットUI / Python 3.13)<br/>System-Assigned Managed Identity"]
        end
    end

    subgraph RG_AI["Azure リソースグループ (Foundry)"]
        Foundry["Microsoft Foundry<br/>(AI Services / Project)<br/>Prompt Agent + LLM Deployment"]
    end

    Graph["Microsoft Graph API<br/>(/me/*, /teams/*, /sites/*, /drives/*)"]

    User -- "HTTPS (チャット / ログイン)" --> ACA
    User -. "OAuth2 認証" .-> AppReg
    ACA -- "① 委任トークン取得 (MSAL)" --> AppReg
    ACA -- "① 委任トークンで呼出" --> Graph
    ACA -- "② Managed Identity<br/>(Foundry User ロール)" --> Foundry
    ACR -. "イメージ Pull" .-> ACA
    ACA -. "ログ出力" .-> LAW
```

| リソース | 役割 |
|---|---|
| **Azure Container Apps** | FastAPI バックエンド・軽量チャット UI・MSAL 認証・Function Calling ループ・Graph API クライアントをホスト |
| **Azure Container Registry** | Python 3.13 コンテナイメージのビルド・保管 |
| **Log Analytics Workspace** | Container Apps の標準出力・稼働ログ基盤 |
| **Microsoft Foundry（Project）** | Prompt Agent（指示文 + 7 つの `FunctionTool` 定義）およびモデルデプロイをホスト |
| **Microsoft Entra ID（アプリ登録）** | サインインユーザーの委任アクセストークン（Microsoft Graph 11 権限）を発行 |

---

## 3. リポジトリのフォルダ構成

```text
foundry-graph-tool-sample/
├── app/
│   ├── main.py                # FastAPI アプリ（チャット API / OAuth2 認証 / 静的 UI 配信）
│   ├── config.py              # 環境変数設定・Graph 11 委任スコープ定義
│   ├── auth.py                # MSAL Authorization Code Flow・セッション別トークン管理
│   ├── agent_runner.py        # Foundry Prompt Agent 呼出・Function Calling ループ（モック対応）
│   ├── graph_client.py        # Microsoft Graph v1.0 非同期 HTTP クライアント
│   ├── static/
│   │   └── index.html         # 軽量チャット UI（サンプルプロンプト・ツール実行履歴表示）
│   └── tools/
│       ├── __init__.py        # 全 7 ツールの JSON Schema 定義・FunctionTool 生成・ディスパッチャ
│       ├── _common.py         # HTML 除去・文字数トリミング・日付範囲フィルタ共通処理
│       ├── calendar.py        # 予定表（GET /me/calendarView）
│       ├── chats.py           # Teams チャット（GET /me/chats, /messages）
│       ├── teams.py           # チーム / チャネル（GET /me/joinedTeams, /channels, /messages）
│       ├── transcripts.py     # 会議文字起こし（GET /me/onlineMeetings, /transcripts, /content）
│       ├── sharepoint.py      # SharePoint 取得・保存（/sites, /drives, /items, PUT /content）
│       └── onedrive.py        # OneDrive 最近のファイル（GET /me/drive/recent）
├── scripts/
│   ├── setup_agent.py         # Foundry Prompt Agent へ全 7 FunctionTool を登録するスクリプト
│   └── setup_entra_app.ps1    # Entra ID アプリ登録（11 委任権限）作成用スクリプト
├── infra/
│   └── deploy_aca.ps1         # Azure Container Apps ビルド＆デプロイ用スクリプト
├── tests/
│   ├── conftest.py            # FakeGraphClient フィクスチャ
│   ├── test_tools.py          # 全 6 領域ツール・フィルタリング処理の単体テスト
│   └── test_agent_runner.py   # Function Calling ループ・FastAPI エンドポイント単体テスト
├── Dockerfile                 # Python 3.13-slim ベースの Container Apps 用イメージ定義
├── .dockerignore              # ビルドコンテキスト除外設定（.env / .venv 等を除外）
├── .env.example               # 環境変数テンプレート
├── pyproject.toml             # 依存関係・pytest / ruff 設定
└── README.md                  # 本ドキュメント
```

---

## 4. 認証・認可の仕組み（2 系統の認証）

本アプリでは、Container Apps 内部から **2 種類の別々の認証（トークン）** を使い分けています。

```mermaid
flowchart LR
    User["サインインユーザー<br/>(ブラウザ)"]
    ACA["Container Apps (Python)<br/>System-Assigned Managed Identity"]
    Graph["Microsoft Graph API"]
    Foundry["Microsoft Foundry<br/>(Prompt Agent)"]

    User -- "MSAL OAuth2 ログイン<br/>(Authorization Code Flow)" --> ACA
    ACA -- "認証①: ユーザー委任トークン<br/>(Graph 11 権限 / 利用者本人のデータ)" --> Graph
    ACA -- "認証②: Managed Identity<br/>(Azure RBAC: Foundry User)" --> Foundry
```

### 認証の役割分担

| 系統 | 対象サービス | 認証主体・方式 | 必要な権限 | 目的 |
|---|---|---|---|---|
| **認証①** | Microsoft Graph API | サインインユーザー本人<br/>（MSAL 委任トークン / `Delegated`） | Graph 委任権限 11 個<br/>＋ テナント管理者同意（`AllPrincipals`） | `/me/*` など利用者本人の予定表・OneDrive・Teams・SharePoint データへアクセスするため |
| **認証②** | Microsoft Foundry | Container App 自身<br/>（System-Assigned Managed Identity） | Foundry リソースに対する Azure RBAC<br/>**`Foundry User`**（`53ca6127-db72-4b80-b1b0-d745d6d5456d`） | Prompt Agent の会話作成（`conversations.create`）・推論（`responses.create`）を実行するため |

> **管理者同意（Admin Consent）について**
> 以下の 11 個の委任権限には `ChannelMessage.Read.All` や `OnlineMeetingTranscript.Read.All`、`Sites.Read.All` など「管理者同意が必須」の権限が含まれます。テナント管理者が事前に全ユーザー向け同意（`AllPrincipals`）を付与しておくことで、一般ユーザーがログイン時に「Need admin approval」でブロックされずに利用できます。
>
> **対象スコープ（11 個）**:
> `User.Read`, `Calendars.Read`, `Chat.Read`, `Channel.ReadBasic.All`, `ChannelMessage.Read.All`, `Team.ReadBasic.All`, `OnlineMeetings.Read`, `OnlineMeetingTranscript.Read.All`, `Files.Read.All`, `Files.ReadWrite.All`, `Sites.Read.All`

---

## 5. 処理シーケンス

この構成の最大のポイントは、**Microsoft Foundry エージェント自身が Microsoft Graph API を直接呼び出すのではなく、Function Calling によって Container Apps 側へ実行を委譲する**点にあります。

1. **利用者が質問を送信**: ブラウザから Container Apps へ質問を送ります（事前に Entra ID でサインインし、利用者本人の Graph 委任トークンをセッションに保持）。
2. **Foundry が必要なツールを判断**: Container Apps から質問を受け取った Foundry Prompt Agent は、登録されている関数スキーマをもとに「どのツールをどの引数で呼ぶべきか」を判断し、最終回答の代わりに **`function_call`（関数名・引数 JSON・`call_id`）** を Container Apps へ返します。
3. **Container Apps が Graph API を実行**: `function_call` を受け取った Container Apps の Python コードが、関数名と引数に合致する Microsoft Graph API を**サインインユーザーの委任トークン**で実行します。
4. **データ整形と結果の返却**: Python 側で期間外データや不要項目を除外・トリミングし、受け取った **`call_id` を紐づけた `function_call_output`** として Foundry へ送り返します（複数ツールの連続・同時呼び出しが必要な場合は 2〜4 を自動ループ）。
5. **最終回答の生成と表示**: Foundry が Graph API の実行結果を踏まえて回答を生成し、Container Apps のチャット画面に回答とツール実行履歴を表示します。

```mermaid
sequenceDiagram
    actor User as 利用者ブラウザ
    participant ACA as Container Apps<br/>(FastAPI / Python 3.13)
    participant Entra as Microsoft Entra ID
    participant Foundry as Microsoft Foundry<br/>(Prompt Agent)
    participant Graph as Microsoft Graph API

    Note over User,Entra: 1. ユーザーサインイン（初回）
    User->>ACA: GET /auth/login
    ACA-->>User: Entra ID 認可画面へリダイレクト (11 スコープ)
    User->>Entra: サインイン
    Entra-->>ACA: GET /auth/callback (認可コード)
    ACA->>Entra: 認可コード → Graph 委任アクセストークン交換 (MSAL)
    Entra-->>ACA: Access Token / Refresh Token (セッション保存)
    ACA-->>User: チャット画面 (/) へリダイレクト

    Note over User,Graph: 2. チャット実行 & Function Calling ループ
    User->>ACA: POST /api/chat (質問送信)
    ACA->>Foundry: conversations / responses.create<br/>(Managed Identity: Foundry User)
    Foundry-->>ACA: function_call 返却<br/>(call_id, name, arguments)

    loop function_call が含まれる間繰り返し
        ACA->>Graph: 該当 Graph API を実行<br/>(Authorization: Bearer ユーザー委任トークン)
        Graph-->>ACA: JSON / テキスト応答
        Note over ACA: 期間外除外・HTML除去・情報量トリミング
        ACA->>Foundry: responses.create<br/>(function_call_output + 同一 call_id)
        Foundry-->>ACA: 最終回答 (または追加の function_call)
    end

    ACA-->>User: 最終回答 + ツール実行履歴 (call_id / 引数 / 結果) を表示
```

---

## 6. 実装済みの Microsoft Graph API ツール（全 6 領域・7 関数）

| ツール名 | 対応 Graph API | 概要 |
|---|---|---|
| `get_calendar_events` | `GET /me/calendarView` | 指定期間の予定・会議情報を取得（キャンセル除外・タイムゾーン指定） |
| `get_teams_chats` | `GET /me/chats` (`$top=50`), `/me/chats/{id}/messages` (`$top=20`) | Teams チャット一覧と指定期間内メッセージを取得（HTML 除去） |
| `get_team_channel_messages` | `GET /me/joinedTeams`, `/teams/{id}/channels`, `.../messages` (`$top=10`) | 参加チーム・チャネルの指定期間内投稿を取得 |
| `get_meeting_transcripts` | `GET /me/onlineMeetings`, `.../transcripts`, `.../content` | 文字起こし（Transcript）が存在する会議の本文を取得・トリミング |
| `get_sharepoint_files` | `GET /sites/{host}:{path}`, `/drives`, `/root:/{path}`, `/children`, `/content` | SharePoint フォルダ内のファイル一覧・本文を取得 |
| `save_sharepoint_file` | `PUT /drives/{id}/root:/{path}/{file}:/content` | 生成した日報・週報ファイルを SharePoint へ保存・上書き |
| `get_recent_onedrive_files` | `GET /me/drive/recent` | OneDrive の最近使ったファイル一覧を取得 |

---

## 7. セットアップ・テスト・デプロイ手順

### 7.1 ローカル環境構築 & 単体テスト

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -e ".[dev]"

# 静的チェック & 単体テスト
ruff check app scripts tests
pytest -v
```

### 7.2 ローカルでのオフライン動作確認（モックモード）

Azure / Entra ID に接続せずチャット UI とツール履歴表示を確認できます。

```powershell
Copy-Item .env.example .env
# .env で MOCK_MODE=true に設定
uvicorn app.main:app --reload
# ブラウザで http://localhost:8000 を開く
```

### 7.3 Entra ID アプリ登録 & Foundry Prompt Agent 登録

```powershell
# 1) Azure CLI ログイン
az login --tenant <your-tenant-id>
az account set --subscription <your-subscription-id>

# 2) Entra ID アプリ登録（11 委任権限）
.\scripts\setup_entra_app.ps1 -TenantId "<your-tenant-id>"

# 3) 必要に応じてテナント全体の管理者同意を付与
az ad app permission admin-consent --id "<your-client-id>"

# 4) .env に FOUNDRY_PROJECT_ENDPOINT / FOUNDRY_MODEL_DEPLOYMENT 等を設定して
#    Foundry Prompt Agent に全 7 ツールを登録
python scripts/setup_agent.py
```

### 7.4 Azure Container Apps へのデプロイ

```powershell
.\infra\deploy_aca.ps1 `
  -SubscriptionId "<your-subscription-id>" `
  -TenantId "<your-tenant-id>" `
  -FoundryProjectEndpoint "https://<resource-name>.services.ai.azure.com/api/projects/<project-name>" `
  -EntraClientId "<your-client-id>" `
  -EntraClientSecret "<your-client-secret>"
```

デプロイ後、スクリプト出力に表示される以下 2 点を設定してください。
1. Foundry リソースに対し、Container App の Managed Identity へ **`Foundry User`**（`53ca6127-db72-4b80-b1b0-d745d6d5456d`）ロールを付与
2. Entra ID アプリ登録の Web リダイレクト URI に `https://<container-app-fqdn>/auth/callback` を追加


