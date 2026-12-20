import pytest
from unittest.mock import Mock
from tdcbanksmx.infraestructure.database.connection import DataManager, funcion_crear_inicializador

@pytest.fixture
def mock_funcion_crear_inicializador():
    return Mock()

def test_inicializar_conexion_exitosamente(tmp_path, mock_funcion_crear_inicializador):
    ruta_db = tmp_path / "test.db"
    ruta_esquema = tmp_path / "esquema.sql"
    ruta_esquema.write_text("CREATE TABLE test (id INTEGER PRIMARY KEY);")

    data_manager = DataManager(
        ruta_db=ruta_db,
        ruta_esquema=ruta_esquema,
        funcion_crear_inicializador=mock_funcion_crear_inicializador,
    )

    data_manager._inicializar_conexion()

    mock_funcion_crear_inicializador.assert_called_once_with(ruta_esquema)
    assert data_manager.conexion is not None

    #pytest src/tdcbanksmx/test/test_db.py