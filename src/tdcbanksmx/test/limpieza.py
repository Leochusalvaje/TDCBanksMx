# limpieza.py
from decimal import Decimal

def normalizar_monto(texto: str) -> Decimal:
    limpio = texto.replace("$", "").replace(",", "").strip()
    return Decimal(limpio)