"""Gabungkan index.html + app.js + logo + data contoh menjadi satu halaman untuk pratinjau Artifact.

Pakai: python tools/buat_artifact.py HASIL.html
"""
import base64
import re
import sys
from pathlib import Path

root = Path(__file__).resolve().parent.parent
if len(sys.argv) != 2:
    sys.exit(__doc__)
h = (root / "index.html").read_text(encoding="utf-8")
js = (root / "app.js").read_text(encoding="utf-8")
logo = "data:image/png;base64," + base64.b64encode((root / "logo-mark.png").read_bytes()).decode()
sample = base64.b64encode((root / "contoh" / "contoh-laporan-daily.xlsx").read_bytes()).decode()
head = re.search(r"<head>(.*?)</head>", h, re.S).group(1)
body = re.search(r"<body>(.*?)</body>", h, re.S).group(1)
head = re.sub(r'<meta (charset|name="(viewport|theme-color|robots)").*?>\n|<link rel="(icon|apple-touch-icon)".*?>\n', "", head)
head = '<meta name="claude:viewport-fit-sides" content="cover">\n' + head
body = body.replace('<script src="vendor/xlsx.full.min.js"></script>', '<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>')
body = body.replace('<script src="vendor/html2canvas.min.js"></script>', '<script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>')
body = body.replace('<script src="app.js"></script>', '<script>window.LD_ARTIFACT=true;window.LD_SAMPLE_B64="' + sample + '";</script>\n<script>\n' + js.replace("logo-mark.png", logo) + "\n</script>")
body = body.replace('src="logo-mark.png"', 'src="' + logo + '"')
Path(sys.argv[1]).write_text(head + body, encoding="utf-8")
print("Tersimpan:", sys.argv[1])
