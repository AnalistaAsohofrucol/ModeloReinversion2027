"""Infraestructura de entrada/salida segura para exportación de archivos Excel.

Proporciona mecanismos de escritura atómica y tolerante a fallos que resuelven
bloqueos de archivos en Windows (por ejemplo, cuando un archivo está abierto en
Microsoft Excel). El flujo escribe primero en un archivo temporal aislado,
ofrece reintentos interactivos en consola si ocurre un error de permisos
(PermissionError) y deriva automáticamente a una copia de contingencia con el
sufijo '_nuevo.xlsx' en ejecuciones desatendidas o de auditoría, garantizando cero
pérdida de datos.
"""

from __future__ import annotations

import os
import shutil
import sys
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Optional, Union

try:
    import pandas as pd
except ImportError:
    pd = None  # type: ignore[assignment]


class DirectFileWriter:
    """Escritor básico de archivos para entornos sin pandas o escritura directa.

    Provee una interfaz mínima compatible con el gestor de contexto cuando no
    se dispone de la librería pandas o se requiere volcar contenido crudo
    (texto o bytes) directamente a disco.
    """

    def __init__(self, path: Path) -> None:
        """Inicializa el escritor con la ruta del archivo destino.

        Args:
            path: Ruta del archivo donde se escribirán los datos.
        """
        self.path = Path(path)
        self.temp_path = self.path
        self.target_path: Optional[Path] = None
        self.final_path: Optional[Path] = None
        self.sheets: dict[str, Any] = {}
        self.book: Any = None
        self._file: Any = None

    def write(self, data: Union[str, bytes]) -> int:
        """Escribe texto o bytes abriendo el archivo bajo demanda.

        Args:
            data: Contenido a escribir en disco (cadena de texto o secuencia de bytes).

        Returns:
            Cantidad de caracteres o bytes efectivamente escritos.
        """
        if self._file is None:
            mode = "wb" if isinstance(data, bytes) else "w"
            encoding = None if isinstance(data, bytes) else "utf-8"
            self._file = open(self.path, mode, encoding=encoding)
        return self._file.write(data)

    def close(self) -> None:
        """Cierra el archivo en disco si permanece abierto."""
        if self._file is not None and not self._file.closed:
            self._file.close()

    def __enter__(self) -> DirectFileWriter:
        """Permite utilizar la clase dentro de un bloque with.

        Returns:
            La instancia actual del escritor DirectFileWriter.
        """
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        """Asegura el cierre del archivo al salir del bloque with.

        Args:
            exc_type: Tipo de excepción ocurrida, si la hubo.
            exc_val: Instancia de la excepción ocurrida.
            exc_tb: Objeto de traza de depuración.
        """
        self.close()


def get_fallback_path(target_path: Union[str, Path]) -> Path:
    """Calcula una ruta alternativa disponible para no sobreescribir ni fallar.

    Genera una ruta libre siguiendo la convención '{nombre}_nuevo{extension}'. Si
    dicho archivo ya existe, incorpora una marca de tiempo y un contador
    secuencial para evitar colisiones.

    Args:
        target_path: Ruta del archivo destino original que no pudo escribirse.

    Returns:
        Ruta alternativa que no existe previamente en el sistema de archivos.
    """
    target = Path(target_path)
    parent = target.parent
    stem = target.stem
    suffix = target.suffix

    candidate = parent / f"{stem}_nuevo{suffix}"
    if not candidate.exists():
        return candidate

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate_ts = parent / f"{stem}_nuevo_{timestamp}{suffix}"
    if not candidate_ts.exists():
        return candidate_ts

    counter = 1
    while True:
        candidate_counter = parent / f"{stem}_nuevo_{timestamp}_{counter}{suffix}"
        if not candidate_counter.exists():
            return candidate_counter
        counter += 1


class safe_excel_writer:
    """Gestor de contexto para escritura segura de archivos Excel tolerante a bloqueos.

    Escribe todo el contenido en un archivo temporal aislado para garantizar
    atomicidad (sin archivos a medio escribir si el proceso se interrumpe). Si al
    momento de publicar el archivo final se produce un error de permisos
    (PermissionError por bloqueo en Excel):
    - En terminal interactiva: pide al usuario cerrar el archivo y reintentar o
      guardar en una copia de respaldo.
    - En modo no interactivo o al agotar reintentos: guarda automáticamente en
      una ruta alternativa con el sufijo '_nuevo.xlsx'.

    Args:
        target_path: Ruta destino final donde se debe guardar el archivo.
        engine: Motor de exportación de pandas (por defecto 'openpyxl').
        max_retries: Cantidad máxima de reintentos interactivos en caso de bloqueo.
        fallback: Si es True, guarda en una copia de respaldo cuando el archivo esté bloqueado.
        writer_factory: Creador opcional de escritor personalizado a partir de una ruta.
        **kwargs: Opciones adicionales que se entregan directamente a pandas.ExcelWriter.
    """

    def __init__(
        self,
        target_path: Union[str, Path],
        engine: str = "openpyxl",
        max_retries: int = 3,
        fallback: bool = True,
        writer_factory: Optional[Callable[[Path], Any]] = None,
        **kwargs: Any,
    ) -> None:
        """Configura los parámetros para la escritura segura del archivo.

        Args:
            target_path: Ruta destino final donde se debe guardar el archivo.
            engine: Motor de exportación de pandas (por defecto 'openpyxl').
            max_retries: Cantidad máxima de reintentos interactivos en caso de bloqueo.
            fallback: Si es True, guarda en una copia de respaldo cuando el archivo esté bloqueado.
            writer_factory: Creador opcional de escritor personalizado a partir de una ruta.
            **kwargs: Opciones adicionales que se entregan directamente a pandas.ExcelWriter.
        """
        self.target_path = Path(target_path).resolve()
        self.engine = engine
        self.max_retries = max(0, int(max_retries))
        self.fallback = bool(fallback)
        self.writer_factory = writer_factory
        self.kwargs = kwargs

        self.temp_path: Optional[Path] = None
        self.writer: Any = None
        self.final_path: Optional[Path] = None

    def __enter__(self) -> Any:
        """Crea el archivo temporal aislado e inicializa el escritor de Excel.

        Returns:
            Objeto escritor (instancia de pandas.ExcelWriter, DirectFileWriter
            o la fábrica provista) configurado para escribir en el archivo temporal.
        """
        self.target_path.parent.mkdir(parents=True, exist_ok=True)
        uid = uuid.uuid4().hex[:8]
        self.temp_path = self.target_path.parent / f".~tmp_{self.target_path.stem}_{uid}{self.target_path.suffix}"

        if self.writer_factory is not None:
            self.writer = self.writer_factory(self.temp_path)
        elif pd is not None:
            self.writer = pd.ExcelWriter(self.temp_path, engine=self.engine, **self.kwargs)
        else:
            self.writer = DirectFileWriter(self.temp_path)

        # Garantiza compatibilidad agregando el método write si el escritor no lo provee de fábrica
        if hasattr(self.writer, "__dict__"):
            self.writer.target_path = self.target_path
            self.writer.temp_path = self.temp_path
            self.writer.final_path = None
            if not hasattr(self.writer, "write"):
                def _write(data: Union[str, bytes]) -> int:
                    """Escribe datos directamente en el archivo temporal intermedio."""
                    mode = "ab" if isinstance(data, bytes) else "a"
                    encoding = None if isinstance(data, bytes) else "utf-8"
                    with open(self.temp_path, mode, encoding=encoding) as f:
                        return f.write(data)
                self.writer.write = _write

        return self.writer

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> bool:
        """Cierra el escritor, traslada el archivo al destino y limpia temporales.

        Si ocurrió una excepción dentro del bloque with, descarta el archivo
        temporal y no sobreescribe el destino original.

        Args:
            exc_type: Tipo de excepción ocurrida en el bloque with, si aplica.
            exc_val: Instancia de la excepción ocurrida.
            exc_tb: Objeto con la traza de la excepción.

        Returns:
            False para que Python continúe propagando cualquier excepción ocurrida.

        Raises:
            FileNotFoundError: Si el archivo temporal intermedio no existe al intentar publicar.
            PermissionError: Si el destino está bloqueado y el mecanismo de respaldo está desactivado.
        """
        if exc_type is not None:
            # Si ocurrió una excepción en el bloque, se descarta el temporal sin alterar el archivo original
            try:
                if hasattr(self.writer, "close"):
                    self.writer.close()
            except Exception:
                pass
            if self.temp_path is not None and self.temp_path.exists():
                try:
                    self.temp_path.unlink()
                except OSError:
                    pass
            return False

        try:
            if hasattr(self.writer, "close"):
                self.writer.close()
        except Exception:
            if self.temp_path is not None and self.temp_path.exists():
                try:
                    self.temp_path.unlink()
                except OSError:
                    pass
            raise

        if self.temp_path is None or not self.temp_path.exists():
            raise FileNotFoundError(f"Archivo temporal no encontrado para guardar en '{self.target_path.name}'.")

        self.final_path = self._publish_with_resilience()
        if hasattr(self.writer, "final_path"):
            self.writer.final_path = self.final_path

        if self.temp_path is not None and self.temp_path.exists():
            try:
                self.temp_path.unlink()
            except OSError:
                pass

        return False

    def _publish_with_resilience(self) -> Path:
        """Intenta mover el temporal al destino original manejando bloqueos y reintentos.

        Returns:
            Ruta final en la que se guardó el archivo (destino original o respaldo).

        Raises:
            PermissionError: Si el archivo está bloqueado y fallback está configurado en False.
        """
        attempts = 0
        while attempts <= self.max_retries:
            try:
                self._publish_file(self.temp_path, self.target_path)
                return self.target_path
            except PermissionError:
                attempts += 1
                if attempts <= self.max_retries and sys.stdin.isatty():
                    prompt_msg = (
                        f"[AVISO] El archivo '{self.target_path.name}' está abierto. "
                        f"Ciérralo y presiona ENTER para reintentar (o 's' para saltar a copia de respaldo)... "
                    )
                    try:
                        user_input = input(prompt_msg).strip().lower()
                    except (EOFError, OSError):
                        user_input = "s"
                    if user_input == "s":
                        break
                else:
                    break

        if self.fallback:
            fallback_path = get_fallback_path(self.target_path)
            self._publish_file(self.temp_path, fallback_path)
            print(
                f"[ALERTA] No se pudo sobrescribir '{self.target_path.name}'. "
                f"Los resultados se guardaron exitosamente en '{fallback_path.name}'."
            )
            return fallback_path
        else:
            if self.temp_path is not None and self.temp_path.exists():
                try:
                    self.temp_path.unlink()
                except OSError:
                    pass
            raise PermissionError(
                f"No se pudo escribir en '{self.target_path.name}' y el mecanismo de fallback esta desactivado."
            )

    @staticmethod
    def _publish_file(src: Path, dst: Path) -> None:
        """Publica el archivo origen en el destino de manera atómica con verificación previa.

        Abre el archivo destino en modo lectura y escritura binaria ('r+b') para
        detectar bloqueos exclusivos de Windows antes de intentar el reemplazo atómico.

        Args:
            src: Ruta del archivo temporal que contiene la información recién escrita.
            dst: Ruta definitiva del archivo destino.

        Raises:
            PermissionError: Si el archivo destino se encuentra abierto por otra aplicación
                o no se tienen permisos de escritura.
        """
        dst.parent.mkdir(parents=True, exist_ok=True)
        if dst.exists():
            # Prueba de apertura para detectar bloqueos exclusivos de Windows/Excel antes de mover
            with open(dst, "r+b"):
                pass
        try:
            os.replace(src, dst)
        except OSError:
            shutil.copyfile(src, dst)
            try:
                src.unlink()
            except OSError:
                pass
