"""
Q版療癒手繪風素材整理與貼圖自動去背腳本
用法：
  python scripts/prepare_chibi_assets.py

功能：
1. 自動將 `assets/療癒手繪風背景/` 的圖片整理移至 `assets/chibi-handdrawn/bg/`
2. 自動將 `assets/貼圖/` 的圖片（支援 PNG / JPG / JPEG / WEBP）整理移至 `assets/chibi-handdrawn/characters/`
3. 針對尚未去背（四個角落非透明）的角色貼圖，自動偵測外圍是「純白底」或「純黑底」，
   從外圍邊界進行 Flood-Fill 去背（黑底會同步將交界抗鋸齒柔邊轉為純白半透明），
   完整保留角色外圍的白色刀模貼紙邊框，並裁切多餘透明邊界存為 RGBA PNG。
"""

from collections import deque
from pathlib import Path
import shutil
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = ROOT / "assets"
CHIBI_DIR = ASSETS_DIR / "chibi-handdrawn"
BG_DIR = CHIBI_DIR / "bg"
CHAR_DIR = CHIBI_DIR / "characters"
DECO_DIR = CHIBI_DIR / "deco"

LEGACY_BG_DIR = ASSETS_DIR / "療癒手繪風背景"
LEGACY_CHAR_DIR = ASSETS_DIR / "貼圖"
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp"}


def sync_legacy_folders() -> None:
    """將原始中文資料夾的素材搬移至標準化的 assets/chibi-handdrawn/ 分類目錄。"""
    BG_DIR.mkdir(parents=True, exist_ok=True)
    CHAR_DIR.mkdir(parents=True, exist_ok=True)
    DECO_DIR.mkdir(parents=True, exist_ok=True)

    if LEGACY_BG_DIR.exists():
        for item in list(LEGACY_BG_DIR.iterdir()):
            if item.is_file():
                target = BG_DIR / item.name
                shutil.move(str(item), str(target))
                print(f"📦 已整理背景：{item.name} -> {target.relative_to(ROOT)}")
        if not any(LEGACY_BG_DIR.iterdir()):
            LEGACY_BG_DIR.rmdir()

    if LEGACY_CHAR_DIR.exists():
        for item in list(LEGACY_CHAR_DIR.iterdir()):
            if item.is_file() and item.suffix.lower() in IMAGE_EXTS:
                target = CHAR_DIR / f"{item.stem}.png"
                if item.suffix.lower() == ".png":
                    shutil.move(str(item), str(target))
                else:
                    Image.open(item).convert("RGBA").save(target, format="PNG")
                    item.unlink()
                print(f"📦 已整理貼圖：{item.name} -> {target.relative_to(ROOT)}")
        if not any(LEGACY_CHAR_DIR.iterdir()):
            LEGACY_CHAR_DIR.rmdir()


def is_outer_white(r: int, g: int, b: int) -> bool:
    """判斷是否為貼圖外圍純白方形背景（避開灰線刀模邊框 ~240）。"""
    return min(r, g, b) >= 246 and (max(r, g, b) - min(r, g, b)) <= 8


def is_outer_black(r: int, g: int, b: int) -> bool:
    """判斷是否為貼圖外圍純黑方形背景（含黑底接近邊緣暗灰像素）。"""
    return max(r, g, b) <= 95 and (max(r, g, b) - min(r, g, b)) <= 16


def remove_outer_bg(img_path: Path) -> Path | None:
    """對白底或黑底貼圖執行外圍 Flood-Fill 去背，保留內部刀模白邊與角色細節。"""
    im = Image.open(img_path).convert("RGBA")
    w, h = im.size
    px = im.load()

    corners = [(0, 0), (w - 1, 0), (0, h - 1), (w - 1, h - 1)]
    if all(px[x, y][3] == 0 for x, y in corners):
        return None

    corner_vals = [px[x, y][:3] for x, y in corners]
    if all(max(rgb) <= 35 for rgb in corner_vals):
        mode = "black"
        matcher = is_outer_black
    elif all(min(rgb) >= 240 for rgb in corner_vals):
        mode = "white"
        matcher = is_outer_white
    else:
        return None

    visited = bytearray(w * h)
    queue: deque[tuple[int, int]] = deque()

    for x in range(w):
        for y in (0, h - 1):
            r, g, b, _ = px[x, y]
            if matcher(r, g, b):
                idx = y * w + x
                if not visited[idx]:
                    visited[idx] = 1
                    queue.append((x, y))
    for y in range(h):
        for x in (0, w - 1):
            r, g, b, _ = px[x, y]
            if matcher(r, g, b):
                idx = y * w + x
                if not visited[idx]:
                    visited[idx] = 1
                    queue.append((x, y))

    cleared: list[tuple[int, int]] = []
    while queue:
        cx, cy = queue.popleft()
        px[cx, cy] = (255, 255, 255, 0)
        cleared.append((cx, cy))
        for nx, ny in ((cx - 1, cy), (cx + 1, cy), (cx, cy - 1), (cx, cy + 1)):
            if 0 <= nx < w and 0 <= ny < h:
                nidx = ny * w + nx
                if not visited[nidx]:
                    r, g, b, a = px[nx, ny]
                    if a > 0 and matcher(r, g, b):
                        visited[nidx] = 1
                        queue.append((nx, ny))

    # 黑底貼圖外緣柔邊抗鋸齒：將緊鄰去背區的灰色過渡像素轉為純白半透明，消除黑邊
    if mode == "black":
        fringe = set()
        for cx, cy in cleared:
            for nx, ny in ((cx - 1, cy), (cx + 1, cy), (cx, cy - 1), (cx, cy + 1)):
                if 0 <= nx < w and 0 <= ny < h and not visited[ny * w + nx]:
                    fringe.add((nx, ny))
        for fx, fy in fringe:
            r, g, b, a = px[fx, fy]
            if a > 0 and max(r, g, b) < 252 and (max(r, g, b) - min(r, g, b)) <= 18:
                lum = int((r + g + b) / 3)
                px[fx, fy] = (255, 255, 255, max(0, min(255, lum)))

    bbox = im.getbbox()
    if bbox:
        left, top, right, bottom = bbox
        pad = 8
        im = im.crop((
            max(0, left - pad),
            max(0, top - pad),
            min(w, right + pad),
            min(h, bottom + pad),
        ))

    out_path = img_path.with_suffix(".png")
    im.save(out_path, format="PNG")
    if img_path != out_path and img_path.exists():
        img_path.unlink()
    return out_path


def main() -> None:
    sync_legacy_folders()
    processed = 0
    skipped = 0
    for img_path in sorted(CHAR_DIR.iterdir()):
        if not img_path.is_file() or img_path.suffix.lower() not in IMAGE_EXTS:
            continue
        result = remove_outer_bg(img_path)
        if result is not None:
            processed += 1
            print(f"✨ 已去背並裁切：{result.name}")
        else:
            skipped += 1
    print(f"\n✅ 完成！新去背 {processed} 張貼圖，略過已透明貼圖 {skipped} 張。")


if __name__ == "__main__":
    main()
