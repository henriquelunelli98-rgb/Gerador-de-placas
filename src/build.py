"""Monta o index.html (arquivo único) a partir de src/app.html + fontes + opentype.js + modelo Excel."""
import base64, os, subprocess, sys
D = os.path.dirname(os.path.abspath(__file__))
R = os.path.dirname(D)
modelo = os.path.join(R, "modelo_pecas_GeraPecas.xlsx")
subprocess.run([sys.executable, os.path.join(D, "gerar_modelo.py"), modelo], check=True)
s = open(os.path.join(D, "app.html"), encoding="utf-8").read()
ot = open(os.path.join(D, "vendor", "opentype.min.js"), encoding="utf-8").read()
s = s.replace("<!--__OPENTYPE__-->", "<script>/* opentype.js 1.3.4 – MIT License, (c) 2020 Frederik De Bleser */\n" + ot + "\n</script>", 1)
s = s.replace("/*__FONTES__*/", open(os.path.join(D, "fontes.js"), encoding="utf-8").read(), 1)
s = s.replace("/*__MODELO__*/", 'const MODELO_XLSX="' + base64.b64encode(open(modelo, "rb").read()).decode() + '";', 1)
assert "__OPENTYPE__" not in s and "__FONTES__" not in s and "__MODELO__" not in s
open(os.path.join(R, "index.html"), "w", encoding="utf-8").write(s)
print("index.html", len(s), "bytes")
