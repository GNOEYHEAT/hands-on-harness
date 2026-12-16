"""PPTX를 슬라이드별 PNG로 내보낸다. 눈으로 확인하지 않으면 겹침·잘림을 놓치기 때문이다.

사용법:
    python render_deck.py --pptx deck.pptx --out-dir _workspace/slug/render

순서대로 시도한다: LibreOffice(soffice) → PowerPoint(Windows COM).
둘 다 없으면 종료 코드 2로 끝난다. 이때는 렌더링 확인을 건너뛰었다고 보고서에 적는다.
"""
import argparse
import os
import shutil
import subprocess
import sys
from pathlib import Path

PS_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject PowerPoint.Application
try {
  $pres = $app.Presentations.Open($env:DECK_PPTX, $true, $false, $false)
  $pres.Export($env:DECK_OUT, 'PNG', 1600, 900)
  $pres.Close()
} finally {
  $app.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
}
"""


def via_soffice(pptx: Path, out: Path) -> bool:
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        for cand in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                     "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
            if Path(cand).exists():
                exe = cand
    if not exe:
        return False
    subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", str(out), str(pptx)],
                   check=True, timeout=300, capture_output=True)
    pdf = out / (pptx.stem + ".pdf")
    pdftoppm = shutil.which("pdftoppm")
    if pdftoppm and pdf.exists():
        subprocess.run([pdftoppm, "-png", "-r", "80", str(pdf), str(out / "slide")],
                       check=True, timeout=300, capture_output=True)
    return pdf.exists()


def via_powerpoint(pptx: Path, out: Path) -> bool:
    if os.name != "nt":
        return False
    shell = shutil.which("pwsh") or shutil.which("powershell")
    if not shell:
        return False
    env = dict(os.environ, DECK_PPTX=str(pptx), DECK_OUT=str(out))
    res = subprocess.run([shell, "-NoProfile", "-NonInteractive", "-Command", PS_SCRIPT],
                         env=env, timeout=300, capture_output=True, text=True, errors="replace")
    if res.returncode != 0:
        print(res.stderr.strip()[:500], file=sys.stderr)
        return False
    return any(out.glob("*.PNG")) or any(out.glob("*.png"))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--out-dir", required=True)
    args = ap.parse_args()
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8", errors="replace")
    pptx, out = Path(args.pptx).resolve(), Path(args.out_dir).resolve()
    if out.exists():
        shutil.rmtree(out)
    out.mkdir(parents=True)
    for name, fn in (("LibreOffice", via_soffice), ("PowerPoint", via_powerpoint)):
        try:
            if fn(pptx, out):
                files = sorted(p.name for p in out.iterdir())
                print(f"[완료] {name}로 렌더링: {out} ({len(files)}개 파일)")
                return 0
        except (subprocess.SubprocessError, OSError) as exc:
            print(f"[실패] {name}: {exc}", file=sys.stderr)
    print("[건너뜀] LibreOffice와 PowerPoint를 모두 쓸 수 없어 렌더링하지 못했다", file=sys.stderr)
    return 2


if __name__ == "__main__":
    sys.exit(main())
