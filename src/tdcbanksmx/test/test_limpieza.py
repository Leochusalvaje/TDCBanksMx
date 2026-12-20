
import pytest
from decimal import Decimal

from tdcbanksmx.test.limpieza import normalizar_monto


@pytest.mark.parametrize(
    "entrada, esperado",
    [
        ("$1,234.50", Decimal("1234.50")),
        ("$2,500.00", Decimal("2500.00")),
        ("100.25", Decimal("100.25")),
        ("$0.50", Decimal("0.50")),
    ],
)
def test_quita_simbolo_y_separador_de_miles(entrada, esperado):
    # Arrange
    # Act
    resultado = normalizar_monto(entrada)

    # Assert
    assert resultado == esperado


@pytest.mark.parametrize(
    "entrada1, esperado1",
    [
        ("$1,234.50", Decimal("1234.50")),
        ("  $99  ", Decimal.conversion),
        ("1234.50", Decimal("1234.50")),
        ("", False),
        ("abc", ValueError),
        ("$-50.00", ValueError)
    ],
)
def test_quita_simbolo_y_separador_de_miles_1(entrada1,esperado1):

    resultado = normalizar_monto(entrada1)
    assert resultado == esperado1

#pytest src/tdcbanksmx/test/test_limpieza.py

def test_assert_1():
    assert 0.1 + 0.2 == 0.3

def test_assert_2():    
    assert Decimal("0.1") + Decimal("0.2") == Decimal("0.3")

def test_assert_3(): 
    assert Decimal("2.50") == Decimal("2.5")

def test_assert_4():     
    assert ""

def test_assert_5(): 
    assert Decimal("0")

    # assert 0.1 + 0.2 == 0.3# falso
    # assert Decimal("0.1") + Decimal("0.2") == Decimal("0.3")#true
    # assert Decimal("2.50") == Decimal("2.5")#true
    # assert [1, 2, 3] == [1, 3, 2]#false
    # assert Decimal("0")#true
    # assert "" #true