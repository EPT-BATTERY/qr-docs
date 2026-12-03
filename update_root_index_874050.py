# -*- coding: utf-8 -*-
import os
p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "index.html")
h = open(p, encoding="utf-8").read()
assert "DOCS = [" in h
assert "0692-874050-2450mAh" not in h, "entry already present"
entry = """DOCS = [
  {slug:'0692-874050-2450mAh', model:'874050 · 2450mAh',
   desc:'Rechargeable Li-ion Battery 874050 3.7V 2450mAh 9.065Wh · Battery information, waste battery management (a-f), signed EU Declaration of Conformity & separate collection markings (EU) 2023/1542',
   tag:'NEW'},
"""
h = h.replace("DOCS = [", entry.rstrip("\n"), 1)
open(p, "w", encoding="utf-8", newline="\n").write(h)
print("root index updated, entries:", h.count("slug:"))
