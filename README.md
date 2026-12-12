# File-compressor

画像、Office文書、PDF、ZIPを圧縮するデスクトップGUIツールです。

**バージョン:** 0.1.0

## 対応形式

- 画像: JPEG、PNG、TIFF
- Office: PPTX、DOCX、XLSX
- PDF
- ZIP（対応形式の内部ファイルを再圧縮）

## インストール

Python 3.9以上を推奨します。

```bash
python -m pip install -r requirements.txt
```

LinuxではTkinterが別途必要になる場合があります。

## 起動

```bash
python File_compressor.py
```

## 使用方法

1. 「ファイル追加」または「フォルダ追加」を使って対象を選択します。
2. プリセットまたはカスタム設定を選びます。
3. 「圧縮実行」を押します。

圧縮後のファイルは元と同じ名前・場所に保存されます。元ファイルは`[original]_元の名前`として退避されます。圧縮効果がない場合は元ファイルを変更しません。

任意のドラッグ&ドロップ機能を使う場合は次をインストールします。

```bash
python -m pip install tkinterdnd2
```

## ライセンス

MIT License
