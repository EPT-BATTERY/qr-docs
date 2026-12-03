# -*- coding: utf-8 -*-
import os
p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "index.html")
h = open(p, encoding="utf-8").read()
assert "DOCS = [" in h
assert "0692-122773-2400mAh-1S1P" not in h, "entry already present"
entry = """DOCS = [
  {slug:'0692-122773-2400mAh-1S1P', model:'122773 · 2400mAh',
   desc:'Rechargeable Li-ion Battery 122773 3.7V 2400mAh 8.88Wh (1S1P) · Battery information, waste battery management (a-f), signed EU Declaration of Conformity & separate collection markings (EU) 2023/1542',
   tag:'NEW'},
"""
h = h.replace("DOCS = [", entry.rstrip("\n"), 1)
open(p, "w", encoding="utf-8", newline="\n").write(h)
print("root index updated, entries:", h.count("slug:"))
