import argparse
from tdcbanksmx.orquestador import ServiceFiles,ServiceTasks
from tdcbanksmx.config import PathsArchivosCriticos,DescripcionArchivosCriticos 
from tdcbanksmx.infraestructure.database.connection import DataManager,funcion_crear_inicializador
import logging
from pathlib import Path

routes=PathsArchivosCriticos(DescripcionArchivosCriticos())
logger=logging.getLogger("main")

def handler_validar_rutas(args:argparse.Namespace) -> None:
    ruta_config=Path(args.config)
    orquestador=ServiceFiles(ruta_config)

def handler_crear_pendientes(args:argparse.Namespace) -> None:
    tareas=ServiceTasks(args.config)
    tareas.generar_tareas_pendientes()

def handler_crear_db()->None:

    db = DataManager(
        ruta_db=Path(routes.DB_ETL),
        ruta_esquema=Path(routes.DB_esquema),
        funcion_crear_inicializador=funcion_crear_inicializador,
    )


def build_parser() -> argparse.ArgumentParser:

    parser = argparse.ArgumentParser( prog="tdcbanksmx",
                                    description="Pruebas de validación en TDCBanksMx"
                                    )
    

    subparsers = parser.add_subparsers(dest="task", required=True)


    parser_val=subparsers.add_parser("validar-rutas", 
                                    help="Valida las rutas de los archivos críticos según la configuración proporcionada.")

    parser_val.add_argument(
        "--config",
        type=Path,
        default=routes.configJson,
        help="Ruta al archivo de configuración"
        )

    parser_val.set_defaults(func=handler_validar_rutas)

    parser_pendientes=subparsers.add_parser("pendientes", help="Se generan los pendientes que consumira el automata")
    parser_pendientes.add_argument(
        "--config",
        type=Path,
        default=routes.configJson,
        help="Ruta al archivo de configuración"
        )
    parser_pendientes.set_defaults(func=handler_crear_pendientes)

    parser_db_etl=subparsers.add_parser("crear-db-etl",help="Asegura la creacion de la base de datos que manipulara los pendientes para poder distinguir los pendientes de los terminados")
    parser_db_etl.add_argument(
        "--config",
        #terminar de configurar parametros
    )

    return parser
