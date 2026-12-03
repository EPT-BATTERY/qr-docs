# -*- coding: utf-8 -*-
import io
h = io.open("index.html", encoding="utf-8").read()
if "0692-103450-2000mAh-EFI-0866" in h:
    print("entry already present, skip")
else:
    entry = """DOCS = [
  {slug:'0692-103450-2000mAh-EFI-0866', model:'EPT 0692 · 103048PH 1500mAh (new)',
   desc:'Rechargeable Li-ion Battery 3.7V 1500mAh 5.55Wh (source sheet) · Waste Battery Management &amp; EU Declaration of Conformity (EU) 2023/1542 · editable batch serial number',
   tag:'NEW'},
"""
    assert "DOCS = [" in h
    h2 = h.replace("DOCS = [", entry.rstrip("\n"), 1)
    n = h2.count("slug:")
    io.open("index.html", "w", encoding="utf-8", newline="\n").write(h2)
    print("root index updated, entries:", n)
