"""オーバーレイ表示（マウス軌跡・キー入力）の共通ユーティリティ.
PILを使用して画像に直接描画することで透過表示に対応します。
"""
from __future__ import annotations

from typing import Dict, Any, List, Optional, Tuple
from PIL import Image, ImageDraw, ImageFont


def convert_tk_event_to_key_name(keysym: str) -> str:
    """Tkinterのkeysymを、録画データで使用する共通形式のキー名に変換する."""
    # recorder_core.py で定義されている WinAPI ベースのキー名に合わせる
    key_map = {
        "Return": "Enter",
        "BackSpace": "BS",
        "Escape": "Esc",
        "space": "Space",
        "Delete": "Del",
        "Prior": "PageUp",
        "Next": "PageDown",
        "Control_L": "Ctrl", "Control_R": "Ctrl",
        "Shift_L": "Shift", "Shift_R": "Shift",
        "Alt_L": "Alt", "Alt_R": "Alt",
        "Win_L": "Win", "Win_R": "Win",
        "Meta_L": "Win", "Meta_R": "Win", # Windowsキーの別名対応
        "Super_L": "Win", "Super_R": "Win"
    }
    
    # マッピングがあればそれを使う
    if keysym in key_map:
        return key_map[keysym]
    
    # 1文字の英字キーは大文字にする
    if len(keysym) == 1 and keysym.isalpha():
        return keysym.upper()
        
    return keysym


def get_input_display_text(click: str, keys: str) -> str:
    """マウスのクリックとキー入力文字列から、表示用のテキストを生成する。"""
    modifiers_found = []
    mouse_found = []
    other_keys_found = []
    modifier_order = ["Ctrl", "Shift", "Alt", "Win"]
    
    if keys and keys != "None":
        k_list = [k.strip() for k in keys.split(",") if k.strip()]
        for k in k_list:
            if k in modifier_order:
                modifiers_found.append(k)
            else:
                # 1文字の英字キーは大文字に固定
                if len(k) == 1 and k.isalpha():
                    k = k.upper()
                other_keys_found.append(k)
    # 修飾キーを規定の順序でソートし、重複を排除
    modifiers_found = sorted(list(set(modifiers_found)), key=lambda x: modifier_order.index(x) if x in modifier_order else 99)
    
    if click and click != "None":
        # カンマ区切りのアクション名形式に対応 (例: "L-Click,Wheel-Up")
        click_parts = [c.strip() for c in click.split(",") if c.strip()]
        action_map = {
            "L-Click": "左クリック",
            "R-Click": "右クリック",
            "M-Click": "中クリック",
            "X1-Click": "戻る",
            "X2-Click": "進む",
            "Wheel-Up": "ホイール▲",
            "Wheel-Down": "ホイール▼",
        }
        for cp in click_parts:
            display = action_map.get(cp)
            if display:
                mouse_found.append(display)
            else:
                # 旧形式との後方互換 (TSVファイルの古いデータ用)
                if "L" in cp: mouse_found.append("左クリック")
                if "R" in cp: mouse_found.append("右クリック")
                if "M" in cp: mouse_found.append("中クリック")

    combined_parts = modifiers_found + mouse_found + other_keys_found
    
    # 修飾キーのみの場合は表示しない（何か具体的操作が含まれる場合のみ表示）
    has_non_modifier = (len(mouse_found) > 0) or (len(other_keys_found) > 0)
    if combined_parts and has_non_modifier:
        return " + ".join(combined_parts)
    return ""


def _hex_to_rgba(hex_color: str, alpha: int = 255) -> Tuple[int, int, int, int]:
    """16進数カラーコードをRGBAに変換する."""
    if not hex_color or hex_color == "":
        return (0, 0, 0, 0)
    hex_color = hex_color.lstrip('#')
    try:
        if len(hex_color) == 6:
            r, g, b = tuple(int(hex_color[i:i+2], 16) for i in range(0, 6, 2))
        elif len(hex_color) == 3:
            r, g, b = tuple(int(hex_color[i:i+1]*2, 16) for i in range(0, 3))
        else:
            return (0, 0, 0, alpha)
        return (r, g, b, alpha)
    except:
        return (0, 0, 0, alpha)


def _get_star_points(cx: float, cy: float, r: float, rotation_deg: float = 0) -> List[Tuple[float, float]]:
    """5外角の星形の頂点を計算する."""
    points = []
    import math
    for i in range(10):
        # 偶数インデックスが外側、奇数インデックスが内側
        angle = math.radians(90 - 36 * i - rotation_deg)
        dist = r if i % 2 == 0 else r * 0.4
        points.append((cx + dist * math.cos(angle), cy - dist * math.sin(angle)))
    return points


def draw_mouse_overlay(
    img: Image.Image,
    x: int, y: int,
    click_info: str,
    scale_x: float, scale_y: float,
    theme: Dict[str, Any],
    ripple_age: float = 0.0,
    ripple_type: str = ""
):
    """マウスのポインタとクリック箇所を画像に描画する."""
    # RGBAのオーバーレイレイヤーを作成してそこに描画
    overlay = Image.new("RGBA", img.size, (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay, "RGBA")
    m_cfg = theme.get("mouse_overlay", {})
    
    # 画像内の座標
    ix = x * scale_x
    iy = y * scale_y

    # 1. 進行中のクリック表現 (押しっぱなし)
    if click_info and click_info != "None":
        c_cfg = None
        if "L-Click" in click_info: c_cfg = m_cfg.get("click_left")
        elif "R-Click" in click_info: c_cfg = m_cfg.get("click_right")
        elif "M-Click" in click_info: c_cfg = m_cfg.get("click_middle")
        elif "X1-Click" in click_info: c_cfg = m_cfg.get("click_x1", {"color": "#FF00FF", "width": 3, "shape": "circle"})
        elif "X2-Click" in click_info: c_cfg = m_cfg.get("click_x2", {"color": "#FF00FF", "width": 3, "shape": "circle"})

        if c_cfg:
            color_hex = c_cfg.get("color", "#FFFF00")
            color = _hex_to_rgba(color_hex, 180) # 若干透過
            width = c_cfg.get("width", 3)
            shape = c_cfg.get("shape", "circle")
            
            r = 12
            if shape == "circle":
                draw.ellipse([ix - r, iy - r, ix + r, iy + r], outline=color, width=width)
            elif shape == "square":
                draw.rectangle([ix - r, iy - r, ix + r, iy + r], outline=color, width=width)
            elif shape == "star":
                draw.polygon(_get_star_points(ix, iy, r), outline=color, width=width)
            elif shape == "rote_star":
                draw.polygon(_get_star_points(ix, iy, r, 36), outline=color, width=width)

    # 2. 波紋 (離した瞬間の演出、フェードアウト)
    if ripple_type and ripple_age > 0:
        c_cfg = m_cfg.get(f"click_{ripple_type}")
        if c_cfg:
            duration = c_cfg.get("ripple_duration", 0.5)
            max_range = c_cfg.get("ripple_range", 20)
            if ripple_age < duration:
                progress = ripple_age / duration
                alpha = int(255 * (1.0 - progress)) # 徐々に透明に
                color_hex = c_cfg.get("color", "#FFFF00")
                color = _hex_to_rgba(color_hex, alpha)
                width = c_cfg.get("width", 2)
                shape = c_cfg.get("shape", "circle")
                
                # 半径は 12 から 12 + max_range まで広がる
                r = 12 + progress * max_range
                if shape == "circle":
                    draw.ellipse([ix - r, iy - r, ix + r, iy + r], outline=color, width=width)
                elif shape == "square":
                    draw.rectangle([ix - r, iy - r, ix + r, iy + r], outline=color, width=width)
                elif shape == "star":
                    draw.polygon(_get_star_points(ix, iy, r), outline=color, width=width)
                elif shape == "rote_star":
                    # 時間経過(age)に応じて回転させる (1秒で180度)
                    spin_angle = 36 + ripple_age * 180
                    draw.polygon(_get_star_points(ix, iy, r, spin_angle), outline=color, width=width)

    # 3. ポインタ本体
    p_cfg = m_cfg.get("pointer", {})
    p_color_hex = p_cfg.get("color", "#FF0000")
    p_color = _hex_to_rgba(p_color_hex, 255) if p_color_hex else None
    p_fill_hex = p_cfg.get("fill", "")
    p_fill = _hex_to_rgba(p_fill_hex, 100) if p_fill_hex else None
    
    p_width = p_cfg.get("width", 2)
    p_shape = p_cfg.get("shape", "circle")
    p_r = p_cfg.get("radius", 6)

    if p_shape == "circle":
        draw.ellipse([ix - p_r, iy - p_r, ix + p_r, iy + p_r], outline=p_color, width=p_width, fill=p_fill)
        if p_color: draw.ellipse([ix - 2, iy - 2, ix + 2, iy + 2], fill=p_color)
    elif p_shape == "square":
        draw.rectangle([ix - p_r, iy - p_r, ix + p_r, iy + p_r], outline=p_color, width=p_width, fill=p_fill)
        if p_color: draw.rectangle([ix - 2, iy - 2, ix + 2, iy + 2], fill=p_color)
    elif p_shape == "star":
        draw.polygon(_get_star_points(ix, iy, p_r), outline=p_color, width=p_width, fill=p_fill)
    elif p_shape == "rote_star":
        draw.polygon(_get_star_points(ix, iy, p_r, 36), outline=p_color, width=p_width, fill=p_fill)
    elif p_shape == "cursor":
        # 基準サイズ 10 としたときのスケーリング
        s = p_r / 10.0
        arrow_points = [
            (ix, iy),                   # 先端
            (ix, iy + 17 * s),          # 左下
            (ix + 4 * s, iy + 13 * s),  # くぼみ（左）
            (ix + 9 * s, iy + 22 * s),  # 足の先端（右側）
            (ix + 12 * s, iy + 20 * s), # 足の先端（左側）
            (ix + 7 * s, iy + 11 * s),  # くぼみ（右）
            (ix + 12 * s, iy + 12 * s), # 右端
        ]
        # 外枠（既定: 黒）と中身（既定: 白）
        fill_color = p_fill if p_fill else (255, 255, 255, 255)
        outline_c = p_color if p_color else (0, 0, 0, 255)
        draw.polygon(arrow_points, fill=fill_color, outline=outline_c)

    # 描画済みレイヤーを元の画像に合成
    if img.mode == "RGBA":
        img.alpha_composite(overlay)
    else:
        img.paste(overlay, (0, 0), overlay)


def draw_input_overlay(
    img: Image.Image,
    inputs_with_age: List[Tuple[str, float]],
    scale_x: float,
    scale_y: float,
    theme: Dict[str, Any],
    target_rect: Optional[List[int]] = None
):
    """入力操作（キー・マウス）の履歴を画像上に描画する.
    
    inputs_with_age: (文字列, 経過時間sec) のリスト (新しいものが先頭)
    target_rect: [x1, y1, x2, y2] 描画対象の範囲 (Noneなら画像全体)
    """
    if not inputs_with_age:
        return

    # RGBAのオーバーレイレイヤーを作成してそこに描画
    overlay = Image.new("RGBA", img.size, (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay, "RGBA")
    k_cfg = theme.get("input_overlay", {})
    m_cfg = theme.get("mouse_overlay", {})
    
    # スケールを考慮 (縦横比維持のフォントサイズなら scale_y を基準にするなど)
    scale = (scale_x + scale_y) / 2.0 if (scale_x > 0 and scale_y > 0) else 1.0
    
    pos_type = k_cfg.get("position", "center")
    font_family = k_cfg.get("font_family", "msgothic.ttc")
    base_font_size = k_cfg.get("font_size", 24)
    font_size = max(8, int(base_font_size * scale))
    
    font_color_hex = k_cfg.get("font_color", "#000000")
    bg_color_hex = k_cfg.get("bg_color", "#FFFFFF")
    # 字幕全体のアウトライン設定
    base_outline_color_hex = k_cfg.get("outline_color", "")
    
    area_offset_x = int(k_cfg.get("offset_x", 0) * scale)
    area_offset_y = int(k_cfg.get("offset_y", 0) * scale)
    text_offset_y = int(k_cfg.get("text_offset_y", -2) * scale)
    max_stack = k_cfg.get("max_stack", 3)
    
    fade_duration = k_cfg.get("fade_duration", 1.0)
    # フェードアウトの開始を 0.5 秒前に変更して滑らかにする
    fade_out_range = 0.5
    fade_out_start = max(0.0, fade_duration - fade_out_range)

    # フォントの読み込み
    font = None
    for f_name in [font_family, "msgothic.ttc", "meiryo.ttc", "arialbd.ttf"]:
        try:
            font = ImageFont.truetype(f_name, font_size)
            break
        except:
            continue
    if not font:
        font = ImageFont.load_default()

    img_w, img_h = img.size
    
    # 描画範囲の決定
    if target_rect:
        tx1, ty1, tx2, ty2 = target_rect
        tw_area, th_area = tx2 - tx1, ty2 - ty1
    else:
        tx1, ty1 = 0, 0
        tw_area, th_area = img_w, img_h

    padding_x = 8
    padding_y = k_cfg.get("padding_y", 5)
    margin = 8
    
    max_stack = k_cfg.get("max_stack", 3)
    display_items = inputs_with_age[:max_stack]
    
    unit_h = (font_size + padding_y * 2 + margin)
    v_pos = k_cfg.get("v_position", "bottom")

    # 開始位置調整 (max_stack に応じて画面中央方向へ押し戻す)
    # 1件なら 20px (端), 5件なら 20 + 4*unit_h (中央寄り)
    # dynamic_margin は「最新の1件（最も内側）」の端からの距離
    dynamic_margin = 20 + (max_stack - 1) * unit_h
    
    if v_pos == "top":
        # 上部表示: 1件目を dynamic_margin (内側) に置く
        base_y = ty1 + dynamic_margin + area_offset_y
    elif v_pos == "center":
        # 全スタック分を考慮した中央
        total_h = unit_h * len(display_items)
        base_y = ty1 + (th_area - total_h) // 2 + area_offset_y
    else: # bottom
        # 下部表示: 1件目を dynamic_margin (内側) に置く
        base_y = ty1 + th_area - dynamic_margin - unit_h + area_offset_y
    
    current_y = base_y
    for i, (raw_text, age) in enumerate(display_items):
        # ... (中略: 色やテキストの準備)
        
        # --- (ここからループ内描画) ---
        # 修飾キーのみの場合は非表示にする
        keys = [k.strip() for k in raw_text.replace(',', ' ').split()]
        modifiers = {"Ctrl", "Alt", "Shift", "Win"}
        has_content = any("クリック" in k for k in keys) or any(k not in modifiers for k in keys)
        if not has_content:
            continue

        display_text = f" {raw_text.replace(',', ' + ')} "
        
        # 透明度の計算
        alpha_factor = 1.0
        if age > fade_out_start:
            alpha_factor = max(0.0, 1.0 - (age - fade_out_start) / fade_out_range)
        if alpha_factor <= 0: continue

        font_alpha = int(255 * alpha_factor)
        bg_alpha = int(200 * alpha_factor)
        c_font = _hex_to_rgba(font_color_hex, font_alpha)
        c_bg = _hex_to_rgba(bg_color_hex, bg_alpha)
        
        box_outline_color_hex = base_outline_color_hex
        if "左クリック" in raw_text: box_outline_color_hex = m_cfg.get("click_left", {}).get("color", "#FF0000")
        elif "右クリック" in raw_text: box_outline_color_hex = m_cfg.get("click_right", {}).get("color", "#0000FF")
        elif "中クリック" in raw_text: box_outline_color_hex = m_cfg.get("click_middle", {}).get("color", "#00FF00")
        elif "戻る" in raw_text: box_outline_color_hex = m_cfg.get("click_x1", {}).get("color", "#FF00FF")
        elif "進む" in raw_text: box_outline_color_hex = m_cfg.get("click_x2", {}).get("color", "#FF00FF")
        
        c_box_outline = _hex_to_rgba(box_outline_color_hex, font_alpha) if box_outline_color_hex else None
        c_text_outline = _hex_to_rgba(base_outline_color_hex, font_alpha) if base_outline_color_hex else None

        try:
            left, top, right, bottom = draw.textbbox((0, 0), display_text, font=font)
            tw, th = right - left, bottom - top
        except:
            tw, th = font.getsize(display_text)

        if pos_type == "left": draw_x = tx1 + 50 + area_offset_x
        elif pos_type == "right": draw_x = tx1 + tw_area - 50 - tw + area_offset_x
        else: draw_x = tx1 + (tw_area - tw) // 2 + area_offset_x

        # 背景ボックス
        final_box_outline = c_box_outline if c_box_outline else c_font
        draw.rectangle([draw_x - padding_x, current_y - padding_y, draw_x + tw + padding_x, current_y + th + padding_y], 
                       fill=c_bg, outline=final_box_outline)

        if c_text_outline:
            for dx, dy in [(-1,0), (1,0), (0,-1), (0,1)]:
                draw.text((draw_x + dx, current_y + dy + text_offset_y), display_text, fill=c_text_outline, font=font)
        draw.text((draw_x, current_y + text_offset_y), display_text, fill=c_font, font=font)
        
        # --- 次の段へ ---
        if v_pos == "top":
            # 上部表示なら、古いものは上に逃がす
            current_y -= (th + padding_y * 2 + margin)
        else:
            # 中央や下部なら、古いものは下に逃がす
            current_y += (th + padding_y * 2 + margin)
        
        # 画面外に十分出たら終了
        if current_y < -unit_h or current_y > img_h + unit_h:
            break

    # 描画済みレイヤーを元の画像に合成
    if img.mode == "RGBA":
        img.alpha_composite(overlay)
    else:
        img.paste(overlay, (0, 0), overlay)


class InputHistoryManager:
    def __init__(self):
        self.history = []  # (text, timestamp)
        self.last_text = None
        self.last_time = -1.0
        # 連続入力とみなす時間は呼び出し元で調整してもよいが、ここでは固定
        self.stack_timeout = 1.0 

    def update(self, current_time, check_text):
        """現在の入力テキストに基づいて履歴を更新する"""
        # 入力がない(離された)場合
        if not check_text:
            # 入力が途切れたので直前のキー情報をリセット
            self.last_text = None
            return

        # 直前の入力と同じ場合
        if check_text == self.last_text:
            # 同じ入力が続いている場合、最後の履歴のタイムスタンプを更新して表示を維持
            # これにより、押しっぱなし中も字幕が消えない
            if self.history and self.history[-1][0] == check_text:
                # 最後の履歴のタイムスタンプを現在時刻に更新
                self.history[-1] = (check_text, current_time)
            self.last_time = current_time
            return

        # 新しい入力を追加
        self.history.append((check_text, current_time))
        self.last_text = check_text
        self.last_time = current_time
        
        # 古すぎる履歴は削除 (描画時にフィルタリングするのでここでは緩めに)
        # 10秒以上前のものは不要
        self.history = [h for h in self.history if current_time - h[1] < 10.0]

    def get_active_inputs(self, current_time, fade_duration):
        """現在表示すべき入力リスト (テキスト, 経過時間) を返す. 新しい順"""
        active = []
        # 新しい順に取得して、古いものは描画しない
        # historyは古い順に入っているため reversed する
        for text, timestamp in reversed(self.history):
            age = current_time - timestamp
            if 0 <= age <= fade_duration:
                active.append((text, age))
        return active


class InputStateTracker:
    """入力状態を追跡し、ダブルクリックなどの判定を行って表示テキストを生成するクラス."""

    def __init__(self) -> None:
        # ボタンごとの最終押下時刻 {btn_name: timestamp}
        self.last_press_time: Dict[str, float] = {}
        # ボタンごとのクリック回数（短時間連打） {btn_name: count}
        self.click_counts: Dict[str, int] = {}
        # 前フレームの押下ボタンセット
        self.prev_buttons: Set[str] = set()
        
        # ダブルクリック判定閾値 (秒)
        self.DOUBLE_CLICK_THRESHOLD = 0.35

    def process_input(self, timestamp: float, click_info: str, keys_info: str) -> str:
        """
        入力情報を受け取り、ダブルクリック判定を行って表示用テキストを返す.
        
        Args:
            timestamp: 現在のタイムスタンプ (秒)
            click_info: "L-Click,R-Click" などのクリック情報文字列
            keys_info: "Ctrl,C" などのキー情報文字列
            
        Returns:
            表示用テキスト (例: "左ダブルクリック + Ctrl")
        """
        # 現在押されているボタンのセット
        current_buttons: Set[str] = set()
        if click_info and click_info != "None":
            parts = [c.strip() for c in click_info.split(",")]
            current_buttons = set(parts)

        # 新たに押されたボタン (Press)
        new_presses = current_buttons - self.prev_buttons
        
        # 対象ボタン
        target_buttons = ["L-Click", "R-Click", "M-Click"]
        
        for btn in target_buttons:
            if btn in new_presses:
                # 押された瞬間
                last_time = self.last_press_time.get(btn, -1.0)
                
                # 前回押下から閾値以内ならカウントアップ
                if last_time >= 0 and (timestamp - last_time < self.DOUBLE_CLICK_THRESHOLD):
                    self.click_counts[btn] = self.click_counts.get(btn, 1) + 1
                else:
                    self.click_counts[btn] = 1 # リセット
                
                self.last_press_time[btn] = timestamp
            
            # ボタンが離されている間、時間が経ちすぎたらカウントリセットする？
            # 次のプレス時に判定すれば良いのでここでは不要。
        
        # ベースのテキスト取得
        display_text = get_input_display_text(click_info, keys_info)
        
        # 置換処理 (現在押されているボタンのみ書き換え対象)
        if "L-Click" in current_buttons and self.click_counts.get("L-Click", 0) >= 2:
            display_text = display_text.replace("左クリック", "左ダブルクリック")
        
        if "R-Click" in current_buttons and self.click_counts.get("R-Click", 0) >= 2:
            display_text = display_text.replace("右クリック", "右ダブルクリック")
            
        if "M-Click" in current_buttons and self.click_counts.get("M-Click", 0) >= 2:
            display_text = display_text.replace("中クリック", "中ダブルクリック")

        self.prev_buttons = current_buttons
        return display_text


def get_processed_inputs(trajectory_data: List[tuple]) -> List[Tuple[float, str]]:
    """
    trajectory_data から (timestamp, display_text) のリストを生成する.
    InputStateTracker のロジック (ダブルクリック判定など) を適用する.
    """
    tracker = InputStateTracker()
    results = []
    
    for row in trajectory_data:
        # row: (t, frame, x, y, click, keys) or (t, x, y, click, keys)
        # 末尾から取得
        t = row[0]
        keys = row[-1]
        click = row[-2]
        
        text = tracker.process_input(t, click, keys)
        if text:
            results.append((t, text))
            
    return results



def get_subtitle_intervals(
    trajectory_data: List[tuple],
    fade_duration: float = 1.0,
    max_stack: int = 3
) -> List[Tuple[float, float, List[str]]]:
    """
    字幕の表示区間と表示内容のリストを計算する.
    
    Returns:
        List of (start_time, end_time, [line1, line2, ...])
        line1 が最新 (UI上では配置によるが、ここでは論理的な順序として新しいデータ順)
    """
    # 1. すべての入力をテキスト化
    events = get_processed_inputs(trajectory_data)
    if not events:
        return []

    # 2. イベント点 (時刻) の収集
    # 入力発生時刻 と 入力フェード終了時刻 が状態変化点になる
    # ただし "連続入力による延長" を考慮する必要があるため、単純な予測は難しい。
    # ここでは InputHistoryManager のロジックを時系列で回して、
    # 状態（表示内容）が変化する区間を記録していくアプローチをとる。
    
    final_intervals = []
    
    current_history: List[Tuple[str, float]] = [] # (text, timestamp)
    last_text = None
    
    # 評価すべき時刻のキュー (昇順)をイベントから作成
    # (動的に追加される expire time も考慮するため、ループ内で next_t を決める)
    
    event_idx = 0
    n_events = len(events)
    
    # 現在時刻
    curr_t = events[0][0]
    
    while True:
        # 1. その時刻における入力イベントを反映 (同時刻に複数ある場合すべて処理)
        while event_idx < n_events and abs(events[event_idx][0] - curr_t) < 1e-9:
            text = events[event_idx][1]
            t = events[event_idx][0]
            
            if text == last_text:
                # 延長: 最後の履歴のタイムスタンプを更新
                if current_history and current_history[-1][0] == text:
                    current_history[-1] = (text, t)
            else:
                # 新規追加
                current_history.append((text, t))
                last_text = text
            
            event_idx += 1
        
        # 3. 現在の表示内容を決定
        active_lines = []
        # history は古い順。reversed で新しい順に評価
        for text, timestamp in reversed(current_history):
            age = curr_t - timestamp
            if 0 <= age <= fade_duration:
                active_lines.append(text)
        
        # 最大表示数制限
        if len(active_lines) > max_stack:
            active_lines = active_lines[:max_stack]
            
        # 4. 次のイベント時刻を探す
        next_t = float('inf')
        
        # A. 次の入力イベント
        if event_idx < n_events:
            next_t = min(next_t, events[event_idx][0])
            
        # B. 現在表示中の各項目のフェードアウト時刻
        for text, timestamp in current_history:
            expire_t = timestamp + fade_duration
            if expire_t > curr_t + 1e-9: # 未来のエクスパイア
                next_t = min(next_t, expire_t)
        
        # C. 終了判定
        if next_t == float('inf'):
             break
        
        # 5. 区間登録 (curr_t ～ next_t)
        if active_lines:
            if final_intervals and \
               abs(final_intervals[-1][1] - curr_t) < 1e-9 and \
               final_intervals[-1][2] == active_lines:
                # 延長
                final_intervals[-1] = (final_intervals[-1][0], next_t, active_lines)
            else:
                final_intervals.append((curr_t, next_t, active_lines))
                
        # 時間を進める
        curr_t = next_t
        
    return final_intervals


def _is_playback_allowed(
    click: str,
    keys: str,
    shortcut_manager: Any
) -> bool:
    """
    指定された入力が再生（表示）許可されているか判定する.
    shortcut_manager が None の場合は全て許可とみなす.
    """
    if not shortcut_manager:
        return True
    
    # マウス+キーの複合文字列を作成して判定する
    # overlay_utils.get_input_display_text と似たロジックだが、
    # shortcut_manager.is_allowed_playback が期待する形式 ("Ctrl+C", "L-Click" 等) に合わせる
    
    modifiers_base = ["Ctrl", "Shift", "Alt", "Win"]
    mods = []
    others = []
    
    if keys and keys != "None":
        k_list = [k.strip() for k in keys.split(",") if k.strip()]
        for k in k_list:
            if k in modifiers_base:
                mods.append(k)
            else:
                if len(k) == 1 and k.isalpha():
                    k = k.upper()
                others.append(k)
    
    # ソート (Ctrl, Shift, Alt, Win)
    mods.sort(key=lambda x: modifiers_base.index(x) if x in modifiers_base else 99)
    
    # クリック
    clicks = []
    if click and click != "None":
        clicks = [c.strip() for c in click.split(",") if c.strip()]

    # 判定対象の組み合わせリストを生成
    # 例: Click="L-Click", Key="Ctrl" -> 判定対象は "Ctrl+L-Click" ?
    # ShortcutManager は "Ctrl+L-Click" のような組み合わせキーを管理している。
    # 複数キー同時押し(Ctrl+C) は "Ctrl+C" で1つのキーとして管理されている。
    # マウスとキーの同時押しは... generate_all_shortcuts を見ると
    # keys + mouse_action の組み合わせがある。
    
    # なので、Modifiers + (OtherKey OR MouseAction) の形を作る
    
    targets = []
    
    # 1. キー入力 (Clickがない場合、あるいはClickと独立して評価?)
    # 通常、キーとマウスが同時記録されていれば、それは「修飾キー+クリック」の可能性が高い。
    # しかし "A" と "L-Click" が同時なら "A+L-Click" ? そんなショートカットは定義されていない。
    # 定義されているのは Modifiers + Key, または Modifiers + Mouse.
    
    # ここでは単純化して、
    # - Modifiers + OtherKey があればそれを判定
    # - Modifiers + ClickAction があればそれを判定
    # いずれかが許可されていれば許可とする（あるいは全て許可？）
    # 「再生が有効にされた入力のみ」 -> どちらか一方でも有効なら表示すべきか、
    # 例えば「Ctrl」が有効、「左クリック」が無効の場合、「Ctrl+左クリック」はどうあるべきか。
    # ShortcutManager上は "Ctrl+L-Click" という1つのエントリがある。
    # なので「現在の入力全体」を表すキー文字列を構築して判定するのが正しい。
    
    # ケースA: Modifiers + Key
    if others:
        for k in others:
            combo = "+".join(mods + [k])
            targets.append(combo)
    
    # ケースB: Modifiers + Click
    if clicks:
        for c in clicks:
            combo = "+".join(mods + [c])
            targets.append(combo)
            
    # ケースC: Modifiers Only (KeyもClickもない)
    if not others and not clicks and mods:
        for m in mods:
            targets.append(m)

    if not targets:
        return True # 何も入力がないフレーム(基本除外されるが念のため)

    # ターゲットのうち1つでも有効なら表示する？
    # それとも全て有効でないとダメ？
    # 入力が複合している場合 (例: "Ctrl+C" と "L-Click" が同時)、
    # 今のシステムでは別々のイベントとして扱いにくい(1行に入っている)。
    # ユーザー意図としては「有効にしたアクションが見えたら表示」でしょう。
    return any(shortcut_manager.is_allowed_playback(t) for t in targets)


def generate_tsv_content(
    trajectory_data: List[tuple],
    start_time: float,
    end_time: float,
    shortcut_manager: Any,
    fps: float = 30.0
) -> str:
    """
    指定範囲、指定フィルタでTSV形式のテキストを生成する.
    データ形式: time(tab)frame(tab)x(tab)y(tab)click(tab)keys
    相対時刻(0.000開始)と、相対フレーム数に変換して出力する.
    """
    lines = []
    
    for row in trajectory_data:
        t = row[0]
        if not (start_time <= t <= end_time):
            continue
            
        # データ構造の正規化
        # (t, frame, x, y, click, keys) OR (t, x, y, click, keys)
        if len(row) == 6:
            _, _, x, y, click, keys = row
        else:
            _, x, y, click, keys = row
        
        # フィルタリング
        if not _is_playback_allowed(click, keys, shortcut_manager):
            continue
            
        # 相対計算
        rel_t = t - start_time
        rel_frame = int(rel_t * fps)
        
        # フォーマット: timestamp(0.3f), frame(int), x, y, click, keys
        line = f"{rel_t:.3f}\t{rel_frame}\t{x}\t{y}\t{click}\t{keys}"
        lines.append(line)
        
    return "\n".join(lines)


def generate_vtt_content(
    trajectory_data: List[tuple],
    start_time: float,
    end_time: float,
    shortcut_manager: Any,
    fade_duration: float,
    max_stack: int
) -> str:
    """
    WebVTT形式の字幕テキストを生成する.
    SRTと似ているが、Headerが必要でタイムスタンプ形式が異なる.
    """
    def _sec_to_vtt_timestamp(sec: float) -> str:
        m, s = divmod(sec, 60)
        h, m = divmod(m, 60)
        ms = int((s - int(s)) * 1000)
        return f"{int(h):02d}:{int(m):02d}:{int(s):02d}.{ms:03d}"

    # 1. フィルタリング
    filtered_data = []
    for row in trajectory_data:
        click = row[-2]
        keys = row[-1]
        
        if _is_playback_allowed(click, keys, shortcut_manager):
            filtered_data.append(row)
            
    # 2. 区間計算
    intervals = get_subtitle_intervals(filtered_data, fade_duration, max_stack)
    
    # 3. フォーマット
    lines = ["WEBVTT", ""]
    
    for s, e, text_lines in intervals:
        valid_s = max(s, start_time)
        valid_e = min(e, end_time)
        
        if valid_s < valid_e:
            rel_s = valid_s - start_time
            rel_e = valid_e - start_time
            block_text = "\n".join(text_lines)
            
            lines.append(f"{_sec_to_vtt_timestamp(rel_s)} --> {_sec_to_vtt_timestamp(rel_e)}")
            lines.append(block_text)
            lines.append("") # 空行
            
    return "\n".join(lines).strip()


def generate_srt_content(
    trajectory_data: List[tuple],
    start_time: float,
    end_time: float,
    shortcut_manager: Any,
    fade_duration: float,
    max_stack: int
) -> str:
    """
    SRT形式の字幕テキストを生成する.
    フィルタリング、フェード、スタック考慮.
    """
    def _sec_to_srt_timestamp(sec: float) -> str:
        m, s = divmod(sec, 60)
        h, m = divmod(m, 60)
        ms = int((s - int(s)) * 1000)
        return f"{int(h):02d}:{int(m):02d}:{int(s):02d},{ms:03d}"

    # 1. フィルタリング
    filtered_data = []
    for row in trajectory_data:
        click = row[-2]
        keys = row[-1]
        
        # 区間計算のため、start_timeより前のデータも必要だが、
        # 「再生が無効にされている入力」は計算からも除外すべき。
        if _is_playback_allowed(click, keys, shortcut_manager):
            filtered_data.append(row)
            
    # 2. 区間計算 (全期間で計算)
    intervals = get_subtitle_intervals(filtered_data, fade_duration, max_stack)
    
    # 3. 指定期間分を抽出してフォーマット
    srt_parts = []
    count = 1
    
    for s, e, lines in intervals:
        valid_s = max(s, start_time)
        valid_e = min(e, end_time)
        
        if valid_s < valid_e:
            rel_s = valid_s - start_time
            rel_e = valid_e - start_time
            text = "\n".join(lines)
            
            srt_parts.append(f"{count}")
            srt_parts.append(f"{_sec_to_srt_timestamp(rel_s)} --> {_sec_to_srt_timestamp(rel_e)}")
            srt_parts.append(f"{text}\n")
            count += 1
            
    return "\n".join(srt_parts)
