# シフト管理アプリ

モダンなWebアプリケーションによるシフト管理システムです。

## 技術スタック

| レイヤー | 技術 |
|---|---|
| フロントエンド | React 19 + TypeScript + Vite |
| スタイル | Tailwind CSS v4 |
| バックエンド | Express.js + TypeScript |
| データベース | SQLite (better-sqlite3) |

## 主な機能

- **週次カレンダービュー** — 週単位でシフトを一覧表示
- **従業員管理** — 従業員の追加・編集・削除、カラー設定
- **シフト管理** — シフトの追加・編集・削除（セル直接クリックで追加可能）
- **統計ダッシュボード** — 週間シフト数・総労働時間・出勤人数を表示
- **レスポンシブ対応** — PC・タブレット対応

## セットアップ

```bash
# 全依存関係インストール
npm run install:all

# 開発サーバー起動（フロント + バックエンド同時）
npm run dev
```

アクセス: http://localhost:5173

## ディレクトリ構成

```
shift-management/
├── frontend/          # React フロントエンド
│   └── src/
│       ├── api/       # API クライアント
│       ├── components/ # UIコンポーネント
│       └── types/     # TypeScript 型定義
├── backend/           # Express バックエンド
│   └── src/
│       ├── index.ts   # APIルーティング
│       └── db.ts      # SQLite 設定
└── data/              # SQLite データベース（自動生成）
```
