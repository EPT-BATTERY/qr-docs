# -*- coding: utf-8 -*-
"""Prepend 14500-800 entry to root index DOCS array (新文档往前插)."""
import io

h = io.open("index.html", encoding="utf-8").read()
new_entry = """DOCS = [
  {slug:'14500-800', model:'14500 · 800mAh (new)',
   desc:'Cylindrical Li-ion Cell INR14/51 3.7V 800mAh 2.96Wh · Battery information, signed EU Declaration of Conformity, SDS Report & Article 74 waste battery guidance (EU) 2023/1542',
   tag:'NEW'},
"""
assert "DOCS = [" in h
h2 = h.replace("DOCS = [", new_entry.rstrip("\n"), 1)
assert "slug:'14500-800'" in h2
n = h2.count("slug:")
assert n == 11, n
io.open("index.html", "w", encoding="utf-8", newline="\n").write(h2)
print("root index updated, entries:", n)
