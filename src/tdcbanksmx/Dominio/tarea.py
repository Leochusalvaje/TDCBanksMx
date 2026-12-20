

from dataclasses import dataclass,field
from pathlib import Path

@dataclass(slots=True)
class Pendiente:
    """Representa una tarea pendiente que debe ser procesada.
    
    Contiene la información necesaria para identificar y rastrear
    una sub-tarea específica dentro del proceso de automatización.
    
    Attributes:
        fecha (int): Identificador o índice de la fecha/período al que pertenece la tarea.
        posicion (int): Posición o ubicación de la tarea dentro del archivo Excel.
        completado (bool): Estado de completación de la tarea.
    """
    
    fecha:int
    posicion:int
    estado:bool

@dataclass(slots=True)
class TareasPendientes:

    """Representa una tarea específica que el autómata debe ejecutar.

    Contiene la información necesaria para identificar el archivo Excel relacionado,
    las carpetas de destino y el desglose de los pendientes.

    Attributes:
        ruta_archivo_excel (Path): La ruta del archivo Excel que se va a procesar.
        ruta_carpeta_destino (Path): La ruta de la carpeta donde se van a guardar
            los archivos generados por el autómata.
        nombre_serie (str): El nombre de la serie que se va a procesar. Este nombre
            se extrae del archivo Excel y se utiliza para nombrar las carpetas.
        diccionario_pendientes (dict[int,Pendiente]): Un diccionarios de objetos Pendiente que
            representan las sub-tareas que el autómata ejecutará. Cada Pendiente
            aporta los siguientes atributos (para evitar tener que abrir la clase
            Pendiente en otros puntos del código):
                - fecha (int): Identificador o índice de la fecha/período.
                - posicion (int): Posición o fila/columna dentro del Excel.
                - completado (bool): Estado de completado del sub-proceso.
    """
    ruta_archivo_excel:Path
    ruta_carpeta_destino:Path
    nombre_serie:str
    diccionario_pendientes:dict[int,Pendiente]=field(default_factory=dict)

    @classmethod
    def to_dict(self) -> dict:
        """Convierte la instancia de TareaPendiente en un diccionario serializable.

        Returns:
            dict: Diccionario con los atributos de la tarea pendiente.
        """
        return {
            "ruta_archivo_excel": str(self.ruta_archivo_excel),
            "ruta_carpeta_destino": str(self.ruta_carpeta_destino),
            "nombre_serie": self.nombre_serie,
            "diccionario_pendientes": {k: v.__dict__ for k, v in self.diccionario_pendientes.items()}
        }
    @classmethod
    def from_dict(cls, data: dict) -> 'TareasPendientes':
        """Crea una instancia de TareaPendiente a partir de un diccionario.

        Args:
            data (dict): Diccionario con los atributos de la tarea pendiente.

        Returns:
            TareaPendiente: Nueva instancia creada a partir del diccionario.
        """
        diccionario_pendientes = {int(k): Pendiente(**v) for k, v in data.get("diccionario_pendientes", {}).items()}
        return cls(
            ruta_archivo_excel=Path(data["ruta_archivo_excel"]),
            ruta_carpeta_destino=Path(data["ruta_carpeta_destino"]),
            nombre_serie=data["nombre_serie"],
            diccionario_pendientes=diccionario_pendientes
        )

    def __repr__(self):
        return (f"Serie: {self.nombre_serie} | "
                f"Archivo: {self.ruta_archivo_excel.name} | "
                f"Pendientes: {len(self.diccionario_pendientes)}")