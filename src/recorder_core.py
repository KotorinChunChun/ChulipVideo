"""録画のコアロジックを扱うモジュール."""
import ctypes
import ctypes.wintypes
import datetime
import os
import threading
import time
from typing import Optional, Dict, List, Any, Callable, Set, Tuple

import cv2
import mss
import numpy as np

from window_utils import WindowUtils
from wgc_capture import WGCCapture
from pynput import mouse


# ---------------------------------------------------------------------------
# VK コード → 入力名 のマッピング定義
# ---------------------------------------------------------------------------
# マウスボタン
_VK_MOUSE: List[Tuple[int, str]] = [
    (0x01, "L"), (0x02, "R"), (0x04, "M"),
    (0x05, "X1"), (0x06, "X2"),
]
# 修飾キー
_VK_MODIFIERS: List[Tuple[int, str]] = [
    (0x11, "Ctrl"), (0x10, "Shift"), (0x12, "Alt"),
    # Win キーは 0x5B / 0x5C の 2 つがあるため _poll_once 内で個別処理
]
# 一般キー
_VK_GENERAL: List[Tuple[int, str]] = [
    (0x0D, "Enter"), (0x20, "Space"), (0x1B, "Esc"),
    (0x08, "BS"), (0x09, "Tab"), (0x2E, "Del"),
]
# ナビゲーションキー
_VK_NAV: List[Tuple[int, str]] = [
    (0x21, "PageUp"), (0x22, "PageDown"),
    (0x23, "End"), (0x24, "Home"), (0x2D, "Insert"),
]
# 方向キー
_VK_ARROW: List[Tuple[int, str]] = [
    (0x25, "Left"), (0x26, "Up"), (0x27, "Right"), (0x28, "Down"),
]
# 特殊キー
_VK_SPECIAL: List[Tuple[int, str]] = [
    (0x2C, "PrintScreen"), (0x13, "Pause"),
    (0x14, "CapsLock"), (0x91, "ScrollLock"),
]

def _build_vk_map() -> List[Tuple[int, str]]:
    """全 VK コードのリストを構築する."""
    vk_list: List[Tuple[int, str]] = []
    vk_list.extend(_VK_MOUSE)
    vk_list.extend(_VK_MODIFIERS)
    vk_list.extend(_VK_GENERAL)
    vk_list.extend(_VK_NAV)
    vk_list.extend(_VK_ARROW)
    vk_list.extend(_VK_SPECIAL)
    # F1-F12
    for vk in range(0x70, 0x7C):
        vk_list.append((vk, f"F{vk - 0x6F}"))
    # A-Z
    for vk in range(0x41, 0x5B):
        vk_list.append((vk, chr(vk)))
    # 0-9
    for vk in range(0x30, 0x3A):
        vk_list.append((vk, chr(vk)))
    return vk_list

# モジュールレベルで1回だけ構築
_ALL_VK: List[Tuple[int, str]] = _build_vk_map()

# 入力名をカテゴリに分類するための定数
_MOUSE_BUTTON_NAMES: Set[str] = {"L", "R", "M", "X1", "X2"}
_MODIFIER_NAMES: Set[str] = {"Ctrl", "Shift", "Alt", "Win"}


class InputAccumulator:
    """フレーム間の入力をスレッドセーフに蓄積するバッファ.

    専用スレッドで高頻度（~1ms 間隔）に GetAsyncKeyState をポーリングし、
    フレーム間で発生したすべての入力を漏れなく検知する。

    蓄積ルール:
    - フレーム間で一度でも押された入力は「押されている」として報告する。
    - 前フレームで報告済みの入力がフレーム間で一瞬でも離された場合は
      「離された」として除外する（即時リリース）。
    - ホイールイベントはフレーム内で重複排除（set）。
    """

    def __init__(self) -> None:
        self._lock = threading.Lock()

        # --- ポーリングによる蓄積データ ---
        # このフレーム間で「押されている」と検知された入力名の集合
        self._ever_pressed: Set[str] = set()
        # このフレーム間で「押下→非押下」に遷移した入力名の集合
        self._ever_released: Set[str] = set()
        # 現在の瞬間に押されている入力名（遷移検出用）
        self._currently_held: Set[str] = set()

        # --- pynput イベントによるホイール蓄積 ---
        self._wheel_events: Set[str] = set()

        # --- 前フレームの出力（リリース判定用）---
        self._prev_frame_buttons: Set[str] = set()
        self._prev_frame_keys: Set[str] = set()

        # --- スレッド管理 ---
        self._stop_event = threading.Event()
        self._poll_thread: Optional[threading.Thread] = None
        self._mouse_listener: Optional[mouse.Listener] = None

    # ===========================
    #  ライフサイクル管理
    # ===========================
    def is_running(self) -> bool:
        """ポーリングスレッドが動作中か."""
        return self._poll_thread is not None and self._poll_thread.is_alive()

    def start(self) -> None:
        """ポーリングスレッドと pynput リスナーを開始する."""
        if self.is_running():
            return
        self._stop_event.clear()

        # ポーリングスレッド
        self._poll_thread = threading.Thread(
            target=self._poll_loop, daemon=True, name="InputPollThread"
        )
        self._poll_thread.start()

        # pynput リスナー（ホイールイベント専用 + X1/X2 のフォールバック）
        self._mouse_listener = mouse.Listener(
            on_click=self._on_pynput_click,
            on_scroll=self._on_pynput_scroll,
        )
        self._mouse_listener.start()

    def stop(self) -> None:
        """ポーリングスレッドと pynput リスナーを停止する."""
        self._stop_event.set()
        if self._poll_thread:
            self._poll_thread.join(timeout=2)
            self._poll_thread = None
        if self._mouse_listener:
            try:
                self._mouse_listener.stop()
            except Exception:
                pass
            self._mouse_listener = None

    # ===========================
    #  ポーリングループ
    # ===========================
    def _poll_loop(self) -> None:
        """高頻度ポーリングループ（~1ms 間隔）."""
        _GetAsyncKeyState = ctypes.windll.user32.GetAsyncKeyState
        while not self._stop_event.is_set():
            self._poll_once(_GetAsyncKeyState)
            # Windows の time.sleep(0.001) は実際 1〜2ms 程度
            time.sleep(0.001)

    def _poll_once(self, _GetAsyncKeyState: Any) -> None:
        """全 VK コードを 1 回ポーリングし、蓄積データを更新する."""
        with self._lock:
            # --- 通常の VK コード ---
            for vk, name in _ALL_VK:
                pressed = bool(_GetAsyncKeyState(vk) & 0x8000)
                if pressed:
                    self._ever_pressed.add(name)
                    self._currently_held.add(name)
                else:
                    if name in self._currently_held:
                        # 押下→非押下 の遷移を検出
                        self._ever_released.add(name)
                        self._currently_held.discard(name)

            # --- Win キー（左右どちらか）---
            win_pressed = bool(
                _GetAsyncKeyState(0x5B) & 0x8000
                or _GetAsyncKeyState(0x5C) & 0x8000
            )
            if win_pressed:
                self._ever_pressed.add("Win")
                self._currently_held.add("Win")
            else:
                if "Win" in self._currently_held:
                    self._ever_released.add("Win")
                    self._currently_held.discard("Win")

    # ===========================
    #  pynput コールバック
    # ===========================
    def _on_pynput_click(self, x: int, y: int, button: Any, pressed: bool) -> None:
        """pynput click handler — X1/X2 のフォールバック検知用."""
        try:
            btn_name = getattr(button, 'name', '')
            val = ""
            if btn_name == 'x1':
                val = "X1"
            elif btn_name == 'x2':
                val = "X2"
            if not val:
                try:
                    if button == mouse.Button.x1: val = "X1"
                    elif button == mouse.Button.x2: val = "X2"
                except Exception:
                    pass
            if val:
                with self._lock:
                    if pressed:
                        self._ever_pressed.add(val)
                        self._currently_held.add(val)
                    else:
                        self._ever_released.add(val)
                        self._currently_held.discard(val)
        except Exception as e:
            print(f"[InputAccumulator] _on_pynput_click エラー: {e}")

    def _on_pynput_scroll(self, x: int, y: int, dx: int, dy: int) -> None:
        """pynput scroll handler — ホイールイベント検知."""
        try:
            val = ""
            if dy > 0:
                val = "Wheel-Up"
            elif dy < 0:
                val = "Wheel-Down"
            if val:
                with self._lock:
                    # set なのでフレーム内の重複は自動排除
                    self._wheel_events.add(val)
        except Exception as e:
            print(f"[InputAccumulator] _on_pynput_scroll エラー: {e}")

    # ===========================
    #  フレームデータ取得
    # ===========================
    def consume_frame(self) -> Tuple[List[str], List[str], List[str]]:
        """蓄積データを返してリセットする（録画ループ・プレビュー用）.

        蓄積ルール:
        - 前フレームに無かった入力 → 今フレームで pressed なら記録する
        - 前フレームに有った入力   → 今フレームで released なら記録しない（即時リリース）

        Returns:
            (click_buttons, event_actions, keys_info)
            - click_buttons: ["L", "R", ...] ポーリング検知のマウスボタン
            - event_actions: ["Wheel-Up", "X1", ...] イベント検知 + X1/X2
            - keys_info: ["Ctrl", "A", ...] キーボードキー
        """
        with self._lock:
            result_buttons: Set[str] = set()
            result_keys: Set[str] = set()

            for inp in self._ever_pressed:
                # このフレーム間で離されたか
                was_released = inp in self._ever_released

                # カテゴリ別に前フレーム出力をチェック
                if inp in _MOUSE_BUTTON_NAMES:
                    was_in_prev = inp in self._prev_frame_buttons
                else:
                    was_in_prev = inp in self._prev_frame_keys

                if was_in_prev:
                    # 前フレームで記録されていた → 離されたら除外
                    if not was_released:
                        # まだ離されていない → 継続
                        if inp in _MOUSE_BUTTON_NAMES:
                            result_buttons.add(inp)
                        else:
                            result_keys.add(inp)
                    # else: 離された → 含めない（即時リリース）
                else:
                    # 前フレームになかった → 新規押下 → 記録する
                    if inp in _MOUSE_BUTTON_NAMES:
                        result_buttons.add(inp)
                    else:
                        result_keys.add(inp)

            # ホイールイベント（瞬間入力）
            wheel_events = list(self._wheel_events)

            # 前フレーム出力を更新
            self._prev_frame_buttons = result_buttons.copy()
            self._prev_frame_keys = result_keys.copy()

            # 蓄積データをリセット
            self._ever_pressed.clear()
            self._ever_released.clear()
            self._wheel_events.clear()

            # --- リスト形式に変換 ---
            # マウスボタン (L/R/M のみ — X1/X2 はイベント側に出す)
            click_buttons = [b for b in ["L", "R", "M"] if b in result_buttons]

            # イベントアクション (X1/X2 + ホイール)
            event_actions: List[str] = []
            for xb in ["X1", "X2"]:
                if xb in result_buttons:
                    event_actions.append(xb)
            event_actions.extend(wheel_events)

            # キーボード (修飾キーを先頭に、その他はソート)
            keys_info: List[str] = []
            for mod in ["Ctrl", "Shift", "Alt", "Win"]:
                if mod in result_keys:
                    keys_info.append(mod)
            for k in sorted(result_keys - _MODIFIER_NAMES):
                keys_info.append(k)

            return click_buttons, event_actions, keys_info

    def snapshot(self) -> Tuple[List[str], List[str], List[str]]:
        """現在の瞬間的な入力状態を返す（蓄積データはリセットしない）.

        録画中のプレビューなど、consume_frame() と競合したくない場合に使用。
        """
        _GetAsyncKeyState = ctypes.windll.user32.GetAsyncKeyState
        click_buttons: List[str] = []
        keys_info: List[str] = []

        # マウスボタン
        if _GetAsyncKeyState(0x01) & 0x8000: click_buttons.append("L")
        if _GetAsyncKeyState(0x02) & 0x8000: click_buttons.append("R")
        if _GetAsyncKeyState(0x04) & 0x8000: click_buttons.append("M")

        # X1/X2 もスナップショットで取得
        event_actions: List[str] = []
        if _GetAsyncKeyState(0x05) & 0x8000: event_actions.append("X1")
        if _GetAsyncKeyState(0x06) & 0x8000: event_actions.append("X2")

        # ホイールはスナップショットでは取得不可（瞬間イベントのため）
        # → 蓄積されたホイールイベントだけコピーして返す（消費しない）
        with self._lock:
            for w in self._wheel_events:
                event_actions.append(w)

        # 修飾キー
        if _GetAsyncKeyState(0x11) & 0x8000: keys_info.append("Ctrl")
        if _GetAsyncKeyState(0x10) & 0x8000: keys_info.append("Shift")
        if _GetAsyncKeyState(0x12) & 0x8000: keys_info.append("Alt")
        if (_GetAsyncKeyState(0x5B) & 0x8000) or (_GetAsyncKeyState(0x5C) & 0x8000):
            keys_info.append("Win")

        # 一般キー・ナビゲーション・方向・特殊
        for vk, name in (_VK_GENERAL + _VK_NAV + _VK_ARROW + _VK_SPECIAL):
            if _GetAsyncKeyState(vk) & 0x8000:
                keys_info.append(name)
        # F1-F12
        for vk in range(0x70, 0x7C):
            if _GetAsyncKeyState(vk) & 0x8000:
                keys_info.append(f"F{vk - 0x6F}")
        # A-Z
        for vk in range(0x41, 0x5B):
            if _GetAsyncKeyState(vk) & 0x8000:
                keys_info.append(chr(vk))
        # 0-9
        for vk in range(0x30, 0x3A):
            if _GetAsyncKeyState(vk) & 0x8000:
                keys_info.append(chr(vk))

        return click_buttons, event_actions, keys_info


# ===========================================================================
#  録画ロジック本体
# ===========================================================================
class CapchunScreenLogic:
    """録画処理の実行・管理を行うクラス."""

    def __init__(self, window_utils: WindowUtils) -> None:
        self.window_utils = window_utils
        self.is_recording = False
        self.recording_thread: Optional[threading.Thread] = None
        self.stop_event = threading.Event()
        self.trajectory_data: List[tuple] = []
        self.current_out_path = ""
        self.shortcut_manager: Optional[Any] = None

        # 入力蓄積バッファ
        self._input_accumulator = InputAccumulator()

    # ===========================
    #  入力モニター制御
    # ===========================
    def start_input_monitor(self) -> None:
        """入力モニター（ポーリングスレッド + pynput リスナー）を開始する.

        録画タブを表示した時点で呼び出すことで、
        録画していない間もプレビューで入力を表示できる。
        """
        self._input_accumulator.start()

    def stop_input_monitor(self) -> None:
        """入力モニターを停止する."""
        self._input_accumulator.stop()

    # ===========================
    #  録画制御
    # ===========================
    def start_recording(
        self,
        filepath: str,
        rect: Dict[str, int],
        fps: int,
        hwnd: Optional[Any] = None,
        record_tsv: bool = True,
        exclusive_window: bool = False,
        shortcut_manager: Optional[Any] = None
    ) -> None:
        """録画を開始する."""
        if self.is_recording:
            return

        self.current_out_path = filepath
        self.shortcut_manager = shortcut_manager
        self.stop_event.clear()
        self.is_recording = True
        self.trajectory_data = []

        # 入力モニターが未開始なら開始する
        if not self._input_accumulator.is_running():
            self._input_accumulator.start()

        self.recording_thread = threading.Thread(
            target=self._record_loop,
            args=(filepath, rect, fps, hwnd, record_tsv, exclusive_window)
        )
        self.recording_thread.start()

    def stop_recording(self) -> None:
        """録画を停止するリクエストを送る (非同期).

        入力モニターは停止しない（プレビュー用に継続）。
        """
        self.stop_event.set()
        self.is_recording = False

    def wait_for_stop(self, timeout: Optional[float] = None) -> None:
        """録画スレッドの終了を待機する."""
        if self.recording_thread and self.recording_thread.is_alive():
            self.recording_thread.join(timeout)

    def save_trajectory_tsv(self) -> None:
        """記録されたマウス軌跡データをTSVに保存する."""
        if not self.trajectory_data or not self.current_out_path:
            return

        tsv_path = os.path.splitext(self.current_out_path)[0] + ".tsv"
        data_to_save = list(self.trajectory_data)

        def _save_worker(data: list) -> None:
            try:
                with open(tsv_path, "w", encoding="utf-8") as f:
                    f.write("timestamp\tframe\tx\ty\tclick\tkeys\n")
                    for row in data:
                        f.write(f"{row[0]}\t{row[1]}\t{row[2]}\t{row[3]}\t{row[4]}\t{row[5]}\n")
            except Exception as e:
                print(f"TSV保存エラー: {e}")

        threading.Thread(target=_save_worker, args=(data_to_save,)).start()

    # ===========================
    #  入力状態取得（フィルタリング付き）
    # ===========================
    def get_filtered_input_state(
        self,
        rect: Dict[str, int],
        hwnd: Optional[Any] = None,
        wgc: Optional[Any] = None,
        consume: bool = False
    ) -> tuple[str, List[str], int, int]:
        """
        現在の入力状態を取得し、録画設定に基づいてフィルタリングを行った結果を返す.

        Args:
            rect: 録画対象の矩形 (left, top, width, height)
            hwnd: 録画対象のウィンドウハンドル (デスクトップ録画時はNone)
            wgc: WGCキャプチャインスタンス (任意)
            consume: True=蓄積データを消費(録画用), False=スナップショット(プレビュー用)

        Returns:
            (click_info, keys_info, rel_x, rel_y)
            - click_info: "L-Click", "Wheel-Up", "X1-Click,L-Click" など。入力なしは "None"
            - keys_info: ["Ctrl", "A"] など
            - rel_x, rel_y: 録画領域内の相対座標
        """
        # マウス座標取得 (screen relative)
        pt = ctypes.wintypes.POINT()
        ctypes.windll.user32.GetCursorPos(ctypes.byref(pt))
        cursor_x, cursor_y = pt.x, pt.y

        # 動画内相対座標の計算
        rel_x = cursor_x - rect['left']
        rel_y = cursor_y - rect['top']
        w = rect['width']
        h = rect['height']

        # ベースとなる入力取得
        fg_hwnd = ctypes.windll.user32.GetForegroundWindow()

        # WGCかつウィンドウ録画時のみ、アクティブウィンドウチェックを行う
        # アクティブでなければ入力は一切記録しない ("None", [])
        if wgc and hwnd:
            if fg_hwnd != hwnd:
                return "None", [], rel_x, rel_y

        click_buttons, event_actions, keys_info = self._get_input_state(consume=consume)
        is_desktop_recording = (hwnd is None)

        # --- デスクトップ録画時のフィルタリング ---
        if is_desktop_recording:
            # A. キー入力フィルタリング: アクティブウィンドウが録画領域内にあるか
            if keys_info:
                fg_rect = self.window_utils.get_window_rect(fg_hwnd)
                if fg_rect:
                    # 中心計算
                    cx = fg_rect['left'] + fg_rect['width'] / 2
                    cy = fg_rect['top'] + fg_rect['height'] / 2

                    # 録画領域
                    r_left = rect['left']
                    r_top = rect['top']
                    r_right = r_left + rect['width']
                    r_bottom = r_top + rect['height']

                    # 中心が領域外ならキー入力を無効化
                    if not (r_left <= cx < r_right and r_top <= cy < r_bottom):
                        keys_info = []
                else:
                    # 情報取得失敗時は念のため除外
                    keys_info = []

            # B. マウスクリック座標フィルタリング (ポーリングベースのLRMのみ)
            # ※ ホイール/X1/X2 はイベント型なので座標チェックしない
            if click_buttons:
                if not (0 <= rel_x < w and 0 <= rel_y < h):
                    click_buttons = []

        # --- click_info の構築 ---
        # ポーリングベースのボタンをアクション名に変換
        click_parts: List[str] = []
        btn_map = {"L": "L-Click", "R": "R-Click", "M": "M-Click"}
        for btn in click_buttons:
            mapped = btn_map.get(btn)
            if mapped:
                click_parts.append(mapped)

        # イベントベースの入力をアクション名に変換
        evt_map = {"X1": "X1-Click", "X2": "X2-Click", "Wheel-Up": "Wheel-Up", "Wheel-Down": "Wheel-Down"}
        for evt in event_actions:
            mapped = evt_map.get(evt)
            if mapped:
                click_parts.append(mapped)

        # click_info 文字列を構築（カンマ区切りで複数入力を表現）
        if click_parts:
            click_info = ",".join(click_parts)
        else:
            click_info = "None"

        # --- 共通フィルタリング (Shortcut Manager) ---
        allow = True  # デフォルトは許可
        if self.shortcut_manager:
            # 組み合わせ文字列を生成
            modifiers: List[str] = []
            others: List[str] = []
            for k in keys_info:
                if k in ["Ctrl", "Shift", "Alt", "Win"]:
                    modifiers.append(k)
                else:
                    others.append(k)

            allow = False

            # 何も入力がない場合は許可 (None)
            if click_info == "None" and not keys_info:
                allow = True
            else:
                # キーがある場合
                if keys_info:
                    key_str = "+".join(modifiers + others)
                    if self.shortcut_manager.is_allowed(key_str):
                        allow = True

                # クリック/イベントがある場合、各アクションを個別に判定
                if not allow and click_parts:
                    for cp in click_parts:
                        if modifiers:
                            mod_click_str = "+".join(modifiers + [cp])
                            if self.shortcut_manager.is_allowed(mod_click_str):
                                allow = True
                                break
                        else:
                            # 修飾キーなしクリック -> 常に許可方針
                            allow = True
                            break

            if not keys_info:
                # キー入力なしのクリックのみ -> 常に許可（動作履歴として重要）
                allow = True

        if not allow:
            # 記録しない
            click_info = "None"
            keys_info = []

        return click_info, keys_info, rel_x, rel_y

    # ===========================
    #  録画ループ
    # ===========================
    def _record_loop(
        self,
        filepath: str,
        rect: Dict[str, int],
        fps: int,
        hwnd: Optional[Any],
        record_tsv: bool,
        exclusive_window: bool
    ) -> None:
        """録画ループ本体."""
        # コーデック設定
        fourcc = cv2.VideoWriter_fourcc(*'mp4v')

        # 幅・高さは偶数である必要がある
        w = rect['width']
        h = rect['height']
        if w % 2 != 0: w -= 1
        if h % 2 != 0: h -= 1

        out = cv2.VideoWriter(filepath, fourcc, float(fps), (w, h))

        interval = 1.0 / fps
        next_time = time.time() + interval
        start_time = time.time()
        frame_idx = 0

        wgc: Optional[WGCCapture] = None
        if exclusive_window and hwnd:
            try:
                wgc = WGCCapture(hwnd)
                # WGC が正常に初期化されたか確認 (session が None なら失敗)
                if wgc.session is None:
                    # システム/ライブラリの状態により現代的なキャプチャ(WGC)が利用できない場合のフォールバック
                    print("Info: WGC session not initialized, falling back to standard window capture (PrintWindow)")
                    wgc.close()
                    wgc = None
            except Exception as e:
                print(f"WGC Startup Error: {e}")
                wgc = None  # PrintWindow フォールバックを使用

        try:
            with mss.mss() as sct:
                while not self.stop_event.is_set():
                    now = time.time()
                    if now >= next_time:
                        # 追従時にDWMの正確な位置を取得
                        if hwnd and not wgc: # WGC使用時はHWNDから直接取るので追従処理不要
                            try:
                                updated_rect = self.window_utils.get_window_rect(hwnd)
                                if updated_rect:
                                    rect = updated_rect
                            except:
                                pass

                        try:
                            frame = None
                            capture_success = False

                            # Windows Graphics Capture (WGC)
                            if wgc:
                                frame = wgc.get_latest_frame()
                                if frame is not None:
                                    capture_success = True

                            # WGC失敗時または WGC未使用時の独占モード -> PrintWindow
                            if not capture_success and exclusive_window and hwnd:
                                try:
                                    frame_bgr = self.window_utils.capture_exclusive_window(hwnd)
                                    if frame_bgr is not None:
                                        frame = frame_bgr
                                        capture_success = True
                                except Exception:
                                    pass

                            # 通常のmssキャプチャ (独占モードでない場合のみ)
                            if not capture_success and not exclusive_window:
                                img_sct = sct.grab(rect)
                                frame = np.array(img_sct)
                                frame = cv2.cvtColor(frame, cv2.COLOR_BGRA2BGR)
                                capture_success = True

                            if capture_success and frame is not None:
                                # サイズ調整
                                if frame.shape[1] != w or frame.shape[0] != h:
                                    frame = cv2.resize(frame, (w, h))

                                # 入力情報の取得 (consume=True で蓄積データを消費)
                                if record_tsv:
                                    click_info, keys_info, rel_x, rel_y = self.get_filtered_input_state(
                                        rect, hwnd, wgc, consume=True
                                    )

                                    self.trajectory_data.append((
                                        round(now - start_time, 3),
                                        frame_idx,
                                        rel_x,
                                        rel_y,
                                        click_info,
                                        ','.join(keys_info) if keys_info else "None"
                                    ))

                                # フレーム書き込み（TSV設定に関わらず実行）
                                out.write(frame)
                                frame_idx += 1
                        except Exception as e:
                            print(f"Record Error: {e}")

                    next_time += interval
                    # スリープでCPU負荷調整
                    sleep_time = next_time - time.time()
                    if sleep_time > 0:
                        time.sleep(sleep_time)
                else:
                    time.sleep(0.001)

        finally:
            if wgc:
                wgc.close()
            out.release()

    # ===========================
    #  内部: 入力状態取得
    # ===========================
    def _get_input_state(self, consume: bool = False) -> Tuple[List[str], List[str], List[str]]:
        """入力状態を取得する.

        Args:
            consume: True=蓄積データを消費してリセット, False=スナップショット

        Returns:
            (click_buttons, event_actions, keys_info)
        """
        acc = self._input_accumulator
        if acc.is_running():
            if consume:
                # 録画用: 蓄積データを消費してリセット
                return acc.consume_frame()
            elif not self.is_recording:
                # 録画していない時のプレビュー: consume で OK（競合なし）
                return acc.consume_frame()
            else:
                # 録画中のプレビュー: スナップショット（consume と競合しない）
                return acc.snapshot()

        # フォールバック: InputAccumulator が動作していない場合は従来方式
        return acc.snapshot()
