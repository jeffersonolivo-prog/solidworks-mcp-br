"""Teste rápido da conexão com o SolidWorks (não altera nada)."""

import sys

import psutil
import win32com.client

if not any((p.info["name"] or "").lower() == "sldworks.exe" for p in psutil.process_iter(["name"])):
    print("O SolidWorks não está aberto. Abra o programa e rode este teste de novo.")
    sys.exit(1)

sw = win32com.client.dynamic.Dispatch("SldWorks.Application")
rev = sw.RevisionNumber
rev = rev() if callable(rev) else rev
ano = 1992 + int(str(rev).split(".")[0])
print(f"Conectado ao SolidWorks {ano} (revisão {rev}).")
