# -*- coding: utf-8 -*-
import os
p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "index.html")
h = open(p, encoding="utf-8").read()
assert "DOCS = [" in h
assert "0692-14650-1.4Ah" not in h, "entry already present"
entry = """DOCS = [
  {slug:'0692-14650-1.4Ah', model:'14650 · 1400mAh',
   desc:'Li-ion battery 14650-1.4Ah 7.4V 1400mAh 10.36Wh · Battery information, waste battery management, signed EU Declaration of Conformity (incl. battery photos) & separate collection markings (EU) 2023/1542',
   tag:'NEW'},
"""
h = h.replace("DOCS = [", entry.rstrip("\n"), 1)
open(p, "w", encoding="utf-8", newline="\n").write(h)
print("root index updated, entries:", h.count("slug:"))
