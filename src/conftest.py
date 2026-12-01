"""Stubs das APIs do Windows/pywinauto para importar main.py fora do Windows.

A automação real da interface NÃO é exercida aqui: os testes simulam a
fronteira com o sistema (janelas, botões) e usam o código real de validação,
salvamento/confirmação de PDF e retorno.
"""
import ctypes
import sys
from pathlib import Path
from types import ModuleType
from unittest.mock import MagicMock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

if not hasattr(ctypes, "windll"):
    ctypes.windll = MagicMock()
if not hasattr(ctypes, "WINFUNCTYPE"):
    ctypes.WINFUNCTYPE = ctypes.CFUNCTYPE
if "pywinauto" not in sys.modules:
    stub = ModuleType("pywinauto")
    stub.Desktop, stub.keyboard, stub.mouse = MagicMock(), MagicMock(), MagicMock()
    sys.modules["pywinauto"] = stub
