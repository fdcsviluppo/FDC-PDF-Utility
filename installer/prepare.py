# -*- coding: utf-8 -*-
"""Usato da build.bat: stampa la versione del programma e genera i testi dei Termini per l'installer
(TERMINI_IT.txt / TERMS_EN.txt), così installer e programma mostrano sempre lo stesso testo.
Non importa tkinter: legge solo le costanti dal file sorgente."""
import ast
import os

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, "..", "FDC_PDF_Utility.py")
WANTED = ("APP_VERSION", "URL_REPO", "TERMS_IT", "TERMS_EN")

tree = ast.parse(open(SRC, encoding="utf-8").read())
nodes = [n for n in tree.body if isinstance(n, ast.Assign) and getattr(n.targets[0], "id", None) in WANTED]
ns = {}
exec(compile(ast.Module(body=nodes, type_ignores=[]), SRC, "exec"), ns)

for name, fname in (("TERMS_IT", "TERMINI_IT.txt"), ("TERMS_EN", "TERMS_EN.txt")):
    with open(os.path.join(HERE, fname), "w", encoding="utf-8-sig", newline="\r\n") as f:
        f.write(ns[name].strip() + "\n")
print(ns["APP_VERSION"])
