# ChulipVideo (動画クリップ作成ツール) - AI向けコンテキスト情報

このドキュメントは、AIアシスタントが本プロジェクトのコードベース、アーキテクチャ、および設計思想を素早く理解するためのコンテキスト情報を提供します。

## 1. プロジェクト概要
動画から指定範囲の静止画像を切り出したり、操作履歴（マウスクリックやショートカットキー入力）を字幕付きで記録・抽出するためのWindows向けデスクトップアプリケーションです。
主な用途は、システム設定変更作業などのマニュアル、手順書、報告書の効率的な作成支援です。

## 2. エントリポイントと起動モード
アプリケーションは `src/app.py` を起点として実行され、引数に応じて3つのモードに分岐します。
- **`chulip` (デフォルト)**: 動画編集・クリップ取得機能 (`src/ChulipVideo.py`)
- **`capchun`**: スクリーン・ウィンドウ録画機能 (`src/CapchunScreen.py`)
- **`chunap`**: ウィンドウ位置・サイズ調整機能 (`src/ChunapTool.py`)

## 3. ディレクトリと主要ファイル構成
- **ルートディレクトリ**:
  - `requirements.txt`: 依存ライブラリ一覧
  - `README.md`, `README_shortcuts.md`: ユーザー向けマニュアル
  - `ChulipVideo_config.json`: アプリケーションの共通設定ファイル
  - `build.ps1` / `*.spec`: PyInstallerによるビルド用スクリプト
- **`src/` ディレクトリ (コア機能)**:
  - `app.py`: エントリポイント
  - `ChulipVideo.py`: 編集ツールのメインGUI。Tkinterベース。
  - `CapchunScreen.py`: 録画ツールのメインGUI。
  - `ChunapTool.py`: ウィンドウ調整ツール。
  - `config.py`: 設定ファイル（JSON）の読み込み・保存の管理。
  - `export.py`: 画像（PNG等）および動画のエクスポート処理。
  - `overlay_settings_dialog.py` / `overlay_utils.py`: マウスクリックエフェクトやキー入力字幕などのオーバーレイ表示・設定。
  - `recorder_core.py` / `wgc_capture.py`: 画面キャプチャ・録画のコアロジック。
  - `shortcut_manager.py` / `shortcut_settings_dialog.py`: グローバルキー・マウス入力のフック（検知）と設定。
  - `clipboard.py`: 画像をクリップボードにコピーするためのWindows API処理。

## 4. 技術スタック・主要依存ライブラリ
- **GUIフレームワーク**: `tkinter` (Python標準ライブラリ) + `tkinter.ttk`
- **画像・動画処理**:
  - `opencv-python` (`cv2`): 動画ファイルからのフレーム抽出、トリミング、クロップなどのメイン処理。
  - `Pillow` (`PIL`): 画像の加工（文字入れ、合成）とTkinterへの表示用画像変換。
  - `moviepy` / `imageio` / `imageio-ffmpeg`: 動画の書き出しおよび動画操作。
- **画面キャプチャ・録画**:
  - `mss`: クロスプラットフォームな高速スクリーンショット。
  - `winsdk`: Windows Graphics Capture (WGC) 連携。隠れたウィンドウのキャプチャ等に使用。
- **入力デバイスの監視**:
  - `pynput`: キーボードおよびマウスのグローバルフック（バックグラウンドでの操作検知）。
- **Windows OS連携**:
  - `pywin32` / `pywin32-ctypes`: クリップボード操作、特定のウィンドウハンドルの取得など、Windows固有のAPI呼び出し。

## 5. 設計上の留意点
1. **スレッド管理とGUI**: 
   Tkinterはメインスレッドで実行される必要があるため、グローバルフック（`pynput`）のコールバックや録画ループ（`recorder_core.py`）から直接GUIを操作してはいけません。スレッド間通信や `root.after()` を介した処理が必要です。
2. **日本語（マルチバイト文字）対応**: 
   ファイルパスに日本語が含まれる可能性が高いため、標準の `cv2.imread` や `cv2.imwrite` ではエラーが起きる場合があります。`numpy.fromfile` と `cv2.imdecode` などを組み合わせた安全なラッパー（`utils.py` の `imwrite_jp` など）を使用してください。
3. **設定データの永続化**: 
   アプリ共通の設定はexe（またはスクリプト）と同階層の `ChulipVideo_config.json` に保存され、動画ファイル固有の設定（トリム範囲、クロップ位置等）は対象動画ファイルと同階層の `.settings.json` に保存される設計となっています。
4. **モジュールの分離**: 
   巨大なGUIクラス (`VideoCropperApp`) の肥大化を防ぐため、`SeekbarMixin` や `CropHandlerMixin`、`ExportMixin` といった Mixin クラスによる機能分割が行われています。
