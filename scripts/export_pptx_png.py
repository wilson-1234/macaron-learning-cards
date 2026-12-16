"""
階段 3：將 Q版療癒手繪風 PPTX 簡報匯出為高畫質 PDF（預設）或 16:9 PNG 圖檔
用法：
  python scripts/export_pptx_png.py pptx/my-topic.pptx my-topic --pdf
  python scripts/export_pptx_png.py pptx/my-topic.pptx my-topic --png --folder 主題資料夾名稱

輸出：
  --pdf (預設)：pdf/<主題名稱>.pdf
  --png：png/<資料夾名稱>/<主題名稱>-01.png, ... (1920x1080)
"""

from pathlib import Path
import subprocess
import sys

ROOT = Path(__file__).resolve().parent.parent
PNG_DIR = ROOT / "png"
PDF_DIR = ROOT / "pdf"


def export_pptx_to_png(
    pptx_path: Path,
    slug: str,
    width: int = 1920,
    height: int = 1080,
    out_dir: Path | None = None,
) -> list[Path]:
    if not pptx_path.exists():
        raise FileNotFoundError(f"找不到簡報檔案：{pptx_path}")

    target_dir = out_dir or PNG_DIR
    target_dir.mkdir(parents=True, exist_ok=True)
    abs_pptx = str(pptx_path.resolve())
    abs_png_dir = str(target_dir.resolve())

    ps_script = f"""
$ErrorActionPreference = 'Stop'
$ppt = $null
$pres = $null
try {{
    $ppt = New-Object -ComObject PowerPoint.Application
    $pres = $ppt.Presentations.Open('{abs_pptx}', $true, $false, $false)
    $count = $pres.Slides.Count
    for ($i = 1; $i -le $count; $i++) {{
        $num = $i.ToString('00')
        $outPath = Join-Path '{abs_png_dir}' ('{slug}-' + $num + '.png')
        $pres.Slides.Item($i).Export($outPath, 'PNG', {width}, {height})
        Write-Output $outPath
    }}
}} finally {{
    try {{ if ($pres -ne $null) {{ $pres.Close() }} }} catch {{}}
    try {{ if ($ppt -ne $null -and $ppt.Presentations.Count -eq 0) {{ $ppt.Quit() }} }} catch {{}}
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}}
"""
    print(f"🚀 正在透過 PowerPoint 匯出 [{pptx_path.name}] 為 {width}x{height} PNG...")
    res = subprocess.run(
        ["powershell", "-NoProfile", "-Command", ps_script],
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    if res.returncode != 0:
        raise RuntimeError(f"PowerPoint 匯出失敗：\n{res.stderr.strip() or res.stdout.strip()}")

    outputs = [Path(line.strip()) for line in res.stdout.splitlines() if line.strip().endswith(".png")]
    for out in outputs:
        size = out.stat().st_size if out.exists() else 0
        try:
            disp = out.relative_to(ROOT)
        except ValueError:
            disp = out
        print(f"✨ 已輸出：{disp} ({size:,} bytes)")
    return outputs


def export_pptx_to_pdf(pptx_path: Path, pdf_out: Path) -> Path:
    if not pptx_path.exists():
        raise FileNotFoundError(f"找不到簡報檔案：{pptx_path}")
    pdf_out.parent.mkdir(parents=True, exist_ok=True)
    abs_pptx = str(pptx_path.resolve())
    abs_pdf = str(pdf_out.resolve())

    ps_script = f"""
$ErrorActionPreference = 'Stop'
$ppt = $null
$pres = $null
try {{
    $ppt = New-Object -ComObject PowerPoint.Application
    $pres = $ppt.Presentations.Open('{abs_pptx}', $true, $false, $false)
    $pres.SaveAs('{abs_pdf}', 32)
}} finally {{
    try {{ if ($pres -ne $null) {{ $pres.Close() }} }} catch {{}}
    try {{ if ($ppt -ne $null -and $ppt.Presentations.Count -eq 0) {{ $ppt.Quit() }} }} catch {{}}
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}}
"""
    print(f"📄 正在透過 PowerPoint 匯出 PDF：{pdf_out.name}...")
    res = subprocess.run(
        ["powershell", "-NoProfile", "-Command", ps_script],
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    if res.returncode != 0:
        raise RuntimeError(f"PowerPoint 匯出 PDF 失敗：\n{res.stderr.strip() or res.stdout.strip()}")
    print(f"✨ 已輸出 PDF：{pdf_out} ({pdf_out.stat().st_size:,} bytes)")
    return pdf_out


def main() -> None:
    import argparse

    parser = argparse.ArgumentParser(description="將 PPTX 透過本機 PowerPoint 匯出為 PDF（預設）或 16:9 PNG")
    parser.add_argument("pptx_path", type=Path, help="PPTX 簡報檔案路徑")
    parser.add_argument("slug", nargs="?", default=None, help="輸出檔名前綴（預設與檔名相同）")
    parser.add_argument("--pdf", action="store_true", help="匯出為 pdf/<slug>.pdf（未指定 --png 時之預設模式）")
    parser.add_argument("--png", action="store_true", help="匯出為 png/<folder>/<slug>-01.png 序列圖片")
    parser.add_argument("--folder", default=None, help="png/ 下的子資料夾名稱（預設與 slug 相同）")
    args = parser.parse_args()

    slug = args.slug or args.pptx_path.stem
    if args.png:
        folder = args.folder or slug
        export_pptx_to_png(args.pptx_path, slug, out_dir=PNG_DIR / folder)
    else:
        export_pptx_to_pdf(args.pptx_path, PDF_DIR / f"{slug}.pdf")


if __name__ == "__main__":
    main()
