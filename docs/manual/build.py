# manual.html + images/ -> 이미지를 넣은 단일 HTML + PDF (Edge headless)
# 사용: python docs/manual/build.py
import base64, pathlib, re, subprocess

here = pathlib.Path(__file__).resolve().parent
src = (here / "manual.html").read_text(encoding="utf-8")

def inline(m):
    data = base64.b64encode((here / m.group(1)).read_bytes()).decode()
    return f'src="data:image/png;base64,{data}"'

out_html = here / "UnivFilter_사용설명서.html"
out_html.write_text(re.sub(r'src="(images/[^"]+\.png)"', inline, src), encoding="utf-8")

edge = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
out_pdf = here / "UnivFilter_사용설명서.pdf"
subprocess.run([edge, "--headless", "--disable-gpu", "--no-pdf-header-footer",
                f"--print-to-pdf={out_pdf}", out_html.as_uri()], check=True, timeout=120)
print(out_html.name, out_html.stat().st_size // 1024, "KB")
print(out_pdf.name, out_pdf.stat().st_size // 1024, "KB")
