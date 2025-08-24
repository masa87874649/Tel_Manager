# 電話帳管理システム (Tel_Manager)

iPhone連絡先とMicrosoft Outlookの連携を可能にする電話帳管理アプリケーションです。

## 特徴

- **SQLiteデータベース**: 効率的なデータ管理
- **部署管理**: 連絡先を部署別に整理
- **VCFエクスポート**: iPhone連絡帳との互換性
- **Outlookエクスポート**: Microsoft Outlookへの直接エクスポート
- **直感的なGUI**: tkinterベースの使いやすいインターフェース

## 必要な環境

- Python 3.7以上
- Windows OS (Outlook連携のため)

## インストール

1. リポジトリをクローン:
```bash
git clone https://github.com/[あなたのユーザー名]/Tel_Manager.git
cd Tel_Manager
```

2. 仮想環境の作成と有効化:
```bash
python -m venv .venv
.\.venv\Scripts\Activate.ps1  # PowerShell
# または
.\.venv\Scripts\activate.bat  # Command Prompt
```

3. 依存関係のインストール:
```bash
pip install -r requirements.txt
```

## 使用方法

```bash
python Tel_Manager.py
```

## 機能

### 基本機能
- 連絡先の追加、編集、削除
- 部署の管理
- 連絡先の検索

### エクスポート機能
- VCFファイル形式でのエクスポート (iPhone互換)
- Microsoft Outlookへの直接エクスポート

### データ管理
- SQLiteデータベースによる高速なデータアクセス
- 自動バックアップ機能

## データベース構造

### departments テーブル
- `id`: 主キー
- `name`: 部署名

### contacts テーブル
- `id`: 主キー
- `name`: 連絡先名
- `phone`: 電話番号
- `email`: メールアドレス
- `department_id`: 部署ID（外部キー）

## 開発

### 依存関係
- `pywin32`: Windows COM (Outlook連携)
- `tkinter`: GUI (Python標準ライブラリ)
- `sqlite3`: データベース (Python標準ライブラリ)

### プロジェクト構造
```
Tel_Manager/
├── Tel_Manager.py          # メインアプリケーション
├── requirements.txt        # Python依存関係
├── contacts.db            # SQLiteデータベース (自動生成)
├── .gitignore             # Git除外設定
└── README.md              # このファイル
```

## ライセンス

MIT License

## 貢献

1. フォークしてください
2. 機能ブランチを作成してください (`git checkout -b feature/新機能`)
3. 変更をコミットしてください (`git commit -am '新機能を追加'`)
4. ブランチにプッシュしてください (`git push origin feature/新機能`)
5. プルリクエストを作成してください

## 更新履歴

### v2.0.0
- SQLiteデータベースへの移行
- 部署管理機能の追加
- パフォーマンスの大幅改善

### v1.0.0
- 初期リリース
- VCFファイルベースの連絡先管理
- Outlookエクスポート機能
