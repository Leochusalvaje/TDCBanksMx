import sqlite3
from pathlib import Path
from tdcbanksmx.exceptions import ErrorAlConectarBaseDatos, ErrorAlEjecutarTransaccion
import logging
from contextlib import closing
from typing import Callable

from tdcbanksmx.config import PathsArchivosCriticos

logger=logging.getLogger(__name__)



class DatabaseInitializer:
    def __init__(self, esquema: str) -> None:

        self.cache_esquema: str = esquema

    @classmethod
    def _cargar_esquema(cls, ruta_esquema: Path) -> "DatabaseInitializer":
        try:
            if not ruta_esquema.is_file():
                logger.critical(f"No se encontró el archivo de esquema en la ruta: {ruta_esquema}")
                raise FileNotFoundError("No se encontró el archivo de esquema en la ruta especificada."

                )
            
            with open(ruta_esquema,"r",encoding="utf-8") as f:
                contenido=f.read()
            return cls(contenido)
            
        except Exception as e:
            logger.critical(
                "Error al leer el esquema de la base de datos. "
                f"Detalle: {e}"
            )
            raise ErrorAlConectarBaseDatos(
                "No fue posible leer el esquema de la base de datos"
            ) from e


# creamos un funcion fabrica para crear el inicializador de la base de datos, esto nos permite inyectar la dependencia en el DataManager
def funcion_crear_inicializador(ruta_esquema: Path) -> DatabaseInitializer:
    return DatabaseInitializer._cargar_esquema(ruta_esquema)



class DataManager:


    def __init__(self,ruta_db: Path, 
        ruta_esquema:Path,
        funcion_crear_inicializador: Callable[[Path], DatabaseInitializer],timeout_db:int=30) -> None:

        self.timeout_db=timeout_db
        self.ruta_db=ruta_db
        self.ruta_esquema=ruta_esquema
        self.crear_inicializador=funcion_crear_inicializador
        self.conexion=None




    def _inicializar_conexion(self) -> None:
        try:
            if self.ruta_db.is_file() and self.ruta_db.suffix == ".db":
                logger.debug(f"Conectando a la base de datos existente en {self.ruta_db}")
                self.conexion = sqlite3.connect(self.ruta_db,timeout=self.timeout_db)

            else:    



                    logger.warning("Error al conectar a la base de datos del etl,puede deberse a que no existe aun la base de datos intentando crearla desde el esquema")
                    inicializador = self.crear_inicializador(self.ruta_esquema)

                    self.conexion = sqlite3.connect(self.ruta_db,timeout=self.timeout_db)
                    self.conexion.executescript(inicializador.cache_esquema)
                    logger.info(f"Base de datos creada correctamente en {self.ruta_db}")

        except (sqlite3.Error,FileNotFoundError,ErrorAlConectarBaseDatos) as e:
            logger.critical(
                f"No se pudo conectar o crear la base de datos en {self.ruta_db}. Detalle: {e}"
            )
            try:
                if self.conexion:
                    self.conexion.close()
            except sqlite3.Error as close_error:
                logger.error(
                    f"Error al cerrar la conexión a la base de datos después de un fallo o no habia: {close_error}"
                )

            raise ErrorAlConectarBaseDatos(
                "No fue posible conectar o crear la base de datos en la ruta especificada") from e

    
    def __enter__(self):
        self._inicializar_conexion()
        logger.debug("Conexion y transaccion iniciada")
        return self


            
    def __exit__(self, exc_type, exc_value, traceback):

        try:
            if exc_type is not None:
                logger.error(
                    f"Error durante la transacción: {exc_value}. Se realizará un rollback."
                )
                self.conexion.rollback()
            else:

                self.conexion.commit()
                logger.debug("Recurso liberado,cambios efectuados de manera correcta y conexion a base de datos cerrada con  exito")

        except sqlite3.Error as e:
            logger.exception(
                "Error al finalizar la transacción de la base de datos."
            )

            try:
                self.conexion.rollback()
            except sqlite3.Error:
                logger.exception(
                    "También falló el rollback de la transacción."
                )

            raise ErrorAlEjecutarTransaccion(
                "Error al ejecutar la transacción en la base de datos"
            ) from e


        finally:
            self.conexion.close()
            logger.debug("Conexión a base de datos cerrada")
        return False








