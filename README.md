# VBA構造可視化ツール

.xlsm ファイルから VBA マクロのモジュール構造・プロシージャ一覧・呼び出し関係を抽出し、  
Mermaid 形式のコールグラフで可視化する GUI ツールです。

## 機能

- **ドラッグ＆ドロップ** または **ファイル選択ダイアログ** で .xlsm を指定
- モジュール一覧・プロシージャ一覧を JSON で出力
- **Mermaid フローチャート**（`graph TD` + `subgraph`）によるコールグラフ生成
- `Application.Run` 等の動的呼び出しを「解析不能」として警告ログに記録
- Excel を起動せずに解析（`oletools` 使用）

## インストール

```bash
pip install -r requirements.txt
```

> **注意**: ドラッグ＆ドロップには `tkinterdnd2` が必要です。  
> インストールできない場合でもファイル選択ダイアログで動作します。

## 使い方

### GUI モード（デフォルト）

```bash
python vbaVisualizer.py
```

1. ファイルを D&D またはボタンで選択
2. 「▶ 解析実行」をクリック
3. タブで結果を確認（モジュール / プロシージャ / Mermaid / 警告）
4. 「💾 結果を保存」でフォルダを指定して出力

### CLI モード

```bash
python vbaVisualizer.py book.xlsm --output-dir output
python vbaVisualizer.py file1.xlsm file2.xlsm -o results
```

### VBA ソースファイルから直接解析

```bash
python vbaVisualizer.py --no-gui vba_source/ -o output
```

## 出力ファイル

| ファイル | 内容 |
|---------|------|
| `*_modules.json` | モジュール一覧（名前・種別・プロシージャ数） |
| `*_procedures.json` | プロシージャ一覧（モジュール名・名前・種別・行数） |
| `*_callgraph.md` | Mermaid フローチャート |
| `*_warnings.log` | 解析警告（動的呼び出し等） |

## Mermaid 出力例

```mermaid
graph TD
  subgraph Module1["Module1 (Module)"]
    Module1__Main["🔵 Module1.Main"]
    Module1__CalcTotal["🟢 Module1.CalcTotal"]
  end
  subgraph Module2["Module2 (Module)"]
    Module2__ReadData["🔵 Module2.ReadData"]
  end
  Module1__Main --> Module1__CalcTotal
  Module1__Main ==>|qualified| Module2__ReadData
```

## テスト

ダミー xlsm を生成してテスト：

```bash
python create_test_vbaVisualizer.py
python test_vbaVisualizer.py
```

## 制限事項

- `Application.Run`、`CallByName`、`Eval` による動的呼び出しは解析不能（警告ログに記録）
- 文字列結合でプロシージャ名を構築するパターンは検出不可
- `#If ... #Else ... #End If` による条件コンパイルは考慮しない
- WithEvents による暗黙的呼び出しは検出しない
