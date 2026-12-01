"""Sdílená synchronizace pro přístup k Excel souborům napříč manažery.

Modulový zámek musí být na úrovni modulu – každý request si vytváří nové
instance manažerů, takže instanční zámek nechrání souběžné requesty.
"""

from threading import RLock

# Jediný zámek pro open/read/save všech spravovaných Excel souborů
# (Hodiny_Cap.xlsx, týdenní soubory, Hodiny2026.xlsx).
EXCEL_FILES_LOCK = RLock()
