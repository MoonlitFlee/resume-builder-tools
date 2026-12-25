import os, subprocess, urllib.parse, re, sys

CHROME = os.environ.get("CHROME_PATH", r"C:\Program Files\Google\Chrome\Application\chrome.exe")
SRC = sys.argv[1]
BOTTOM_MM = float(sys.argv[2]) if len(sys.argv) > 2 else 5.5

probe = """<script>
window.addEventListener('load',function(){
  var out=[];
  document.querySelectorAll('.page').forEach(function(p,i){
    var pr=p.getBoundingClientRect();
    var last=p.lastElementChild.getBoundingClientRect();
    var h=last.bottom-pr.top+%(b).1f*3.779528;
    out.push('P'+(i+1)+'='+h.toFixed(0)+'('+(h/3.779528).toFixed(1)+'mm)');
  });
  document.title=out.join(' ');
});
</script></body>""" % {"b": BOTTOM_MM}

s = open(SRC, encoding="utf-8").read().replace("</body>", probe)
tmp2 = os.path.join(os.path.dirname(SRC), "_probe3.html")
open(tmp2, "w", encoding="utf-8").write(s)
url = "file:///" + urllib.parse.quote(tmp2.replace("\\", "/"))
# Chrome 的 --dump-dom 输出不保证是当前代码页，必须显式 utf-8 + replace，
# 否则 subprocess 的读取线程会抛 UnicodeDecodeError（Thread-1 _readerthread）
r = subprocess.run([CHROME, "--headless=new", "--disable-gpu", "--no-sandbox",
                    "--virtual-time-budget=3000", "--dump-dom", url],
                   capture_output=True, encoding="utf-8", errors="replace", timeout=180)
try:
    os.remove(tmp2)
except OSError:
    pass
m = re.search(r"<title>([^<]*)</title>", r.stdout or "")
print(m.group(1) if m else "N/A", "| limit 1122px / 297mm")
