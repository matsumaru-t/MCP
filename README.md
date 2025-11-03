# MCP HTA — ファイル共有（SMB）ベースの JSON-RPC サーバ/クライアント

このリポジトリは、外部ランタイムなしで HTA（mshta.exe, JScript）だけで動く、ファイル共有（SMB）経由の JSON-RPC システムです。

## 構成

- `mcp_server.hta` — ファイルベースの JSON-RPC サーバ
- `mcp_client.hta` — JSON-RPC クライアント（`incoming/` に送信し、`outgoing/` をポーリング）
- `mcp_config.json` — 共有フォルダと動作パラメータ
- `tools/` — サーバ側ツール（自動ロード＆自動登録）
	- `register.js` — メソッドレジストリ（`registerMethod`, `listTools`）
	- `loader.js` — `tools/` 配下の `.js` を自動検出し、コメント情報から登録

ディレクトリ（共有先）
- `incoming/` — クライアント→サーバ リクエスト（`.msg`）
- `outgoing/` — サーバ→クライアント レスポンス（`<id>.response.json`）
- `processed/` — サーバが処理済みの `.msg` を移動

## 仕組み（ファイルベース JSON-RPC）

1. クライアントは JSON-RPC 2.0 準拠のリクエストを `incoming/` に `<id>.msg` として書き込みます（原子的に `.tmp` → リネーム）。
2. サーバは `incoming/` をポーリングし、リクエストを処理して `outgoing/<id>.response.json` を書き出します（`.tmp` → リネーム）。
3. クライアントは `outgoing/` をポーリングして自分の `<id>.response.json` を受信し、削除して重複を防ぎます。

サーバは JSON-RPC 2.0 のエラーコードに準拠します：
- -32700 Parse error
- -32600 Invalid Request
- -32601 Method not found
- -32602 Invalid params
- -32603 Internal error

## 設定（`mcp_config.json`）

```
{
	"sharedPath": ".",         // 共有フォルダ（. はカレント）
	"pollInterval": 1000,       // ポーリング間隔（ms）
	"encoding": "utf-8"        // 文字コード
}
```

## ツールの自動登録（`tools/loader.js`）

`tools/` 配下の `.js` は、先頭コメントのメタ情報から自動登録されます。document.write は使わず、同期ロードで安全に動作します。

コメント例（ヘッダ）
```
/*
Tool: excel/read
Description: Read Excel cells with absolute positions; optional formula/style.
Params: {path, sheet?, range?, formulas?, styles?} or [path, sheet?, range?, formulas?, styles?]
Returns: {sheet, range, anchor, size, cells[]}
Example: {path:"C:\\file.xlsx", sheet:"Sheet1", range:"A1:C3"}
Example: ["C:\\file.xlsx", "Sheet1", "A1:C3", true, true]
*/
function readExcel(params){ /* ... */ }
// 推奨: 明示引数で定義（loader が自動でマッピング）
// function readExcel(path, sheet, range, formulas, styles){ /* ... */ }
```

ポイント
- ツール名はスラッシュ区切り（例: `core/echo`, `excel/read`, `excel/write`）
- ファイル内の最初の `function 関数名(...)` を検出し、自動登録
- 引数マッピングの自動化（オブジェクト/配列 → 関数引数）
	- `params` が配列 → そのまま `fn.apply(null, params)`
	- `params` がオブジェクト → シグネチャ順に `params[引数名]` をマッピング
	- 後方互換: 引数がひとつで名前が `params`/`p`/`arg`/`args` の場合は `params` をそのまま渡す
- レジストリ（`register.js`）に `description` / `params` / `returns` に加え `examples` も保存
- `listTools` は `examples` を含むメタ情報を配列で返します

## 利用可能なツール（例）

- core/echo — 入力をそのまま返す
	- 例: params: `{ "hello": "world" }`
- core/sum — 2 つの数値の和（配列 or オブジェクト形式）
	- 例: params: `[1,2]` / `{a:1,b:2}`
- core/time — 現在時刻の文字列
- excel/sheets/read — Excel のセルを読み込み（位置、オプションで数式/スタイル）
- excel/sheets/write — 住所指定で値/数式/スタイルを書き込み（保存フラグあり）
- excel/sheets/list — 指定ブックのワークシート名を配列で返す
- excel/sheets/add — 新しいワークシートを追加（名前/位置の指定と保存フラグ）

- fs/list — ディレクトリ一覧（ワイルドカード可）
- fs/read — テキストファイル読み込み（encoding 指定可・既定 utf-8）
- fs/write — テキストファイル書き込み（encoding 指定可・既定 utf-8）
- fs/stat — ファイル/フォルダ情報（種別・サイズ・日時など）
- fs/mkdir — フォルダ作成（再帰的に作成）
- fs/delete — ファイル/フォルダ削除（フォルダは recursive=true 必須）

Excel 系は Windows + Excel COM が必要です（`Excel.Application`）。

## 送受信例（JSON-RPC）

リクエスト（core/sum）
```
{
	"jsonrpc": "2.0",
	"id": "1234",
	"method": "core/sum",
	"params": [1, 2]
}
```

レスポンス
```
{
	"jsonrpc": "2.0",
	"id": "1234",
	"result": 3
}
```

## 使い方（手順）

1. `mcp_server.hta` を起動（ログに処理状況が出ます）。
2. `mcp_client.hta` を起動してメソッド名と params を入力し送信（対応ツールがある場合は Examples が表示され、クリックで貼り付け可能）。
3. クライアントは自動で `outgoing/` をポーリングし、該当レスポンスを受信・表示します。

## 補足

- ファイル書き込みは `.tmp` → リネームで原子的に行います。
- 実運用では共有の権限・ネットワークの安定性をご確認ください。