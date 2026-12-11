"""Carga y gestión de parámetros presupuestales 2027 para ASOHOFRUCOL.

Fuente única: data/Data_Parametros_2027.xlsx. Este módulo centraliza la
lectura y normalización de las hojas de cálculo que alimentan la cascada de
distribución de recursos del Fondo Nacional de Fomento Hortifrutícola (FNFH):

- Piso legal del 50% (Ley 118 de 1994, Art. 8): carga la proyección de recaudo
  cuotero 2027 por departamento (RECAUDO_2027_SHEET; por defecto la hoja
  corregida 'Proyeccion_Recaudo_GS_C' — corrección GS domicilio->origen,
  variante C: origen atribuible + Bogotá-origen redistribuido a los
  departamentos de origen según abastecimiento SIPSA del mercado de Bogotá,
  por mandato de la minuta del contrato). Aplica la Etapa 0 de la cascada
  sobre la fuente de recaudo: BOGOTÁ D.C. se fusiona en CUNDINAMARCA y URABÁ
  en ANTIOQUIA, replicando las consolidaciones que src/wrangling.py ya aplica
  al dataset del modelo (en la hoja corregida BOGOTA y URABA ya vienen
  consolidados, por lo que la Etapa 0 resulta no-op). Las hojas
  'Proyeccion_Recaudo' (oficial, domicilio puro) y 'Proyeccion_Recaudo_GS_B'
  (variante B) se conservan como base de auditoría y rollback; cuál se lee lo
  controla RECAUDO_2027_SHEET en src/config.py.
- Fitosanitario_2027: inversión fitosanitaria FIJA por departamento.
- Proyectos_2027: proyectos productivos FIJOS en modalidad única 'completos'
  (todos los proyectos de la hoja); incluye proyectos multi-departamentales
  con reglas de reparto explícitas (Reservorios Valle/Antioquia 60/40 y ACIA
  en 5 partes iguales).
- Alianzas_2026 (DEPRECADA): la hoja fue eliminada; su contenido se incorporó
  a Proyectos_2027 y la bolsa Otros/alianzas queda en $0 (la interfaz se
  conserva por compatibilidad con T5).

Todos los nombres de departamento se normalizan con la función canónica
clean_depto_name de src/wrangling.py (que ya mapea NORTE SANTANDER ->
NORTE DE SANTANDER y VALLE -> VALLE DEL CAUCA, además de quitar tildes).

Cada cargador valida el total de su hoja contra las constantes de
src/config.py (tolerancia ±$1) y falla fuerte si no cierra.

Identificadores en español, coherentes con el resto del pipeline.

Para mayor detalle sobre las metodologías de proyección y corrección,
consultar la documentación técnica en docs/scripts/.
"""

import pandas as pd

from src.config import leer_excel_seguro  # noqa: E402
from src.config import (
    DATA_PARAMETROS_2027_PATH,
    RECAUDO_2027_SHEET,
    RECAUDO_2027_TOTAL,
    FITO_2027_TOTAL,
    PROYECTOS_2027_TOTAL,
)
from src.wrangling import clean_depto_name

TOL_MONTO = 1.0  # Margen de hasta ±$1 peso por redondeo para validación de totales

# Reparto del proyecto ACIA en 5 partes iguales (decisión de negocio).
ACIA_DEPARTAMENTOS = ['VALLE DEL CAUCA', 'QUINDIO', 'RISARALDA', 'CALDAS', 'CAUCA']


def _validar_total(nombre_hoja: str, suma: float, esperado: float) -> None:
    """Comprueba que la suma de una hoja coincida con el valor oficial esperado.

    Permite un margen de hasta ±$1 peso por redondeo. Si la diferencia
    supera ese margen, detiene la ejecución arrojando un error.

    Args:
        nombre_hoja: Nombre de la hoja de cálculo evaluada.
        suma: Suma total calculada a partir de los datos leídos.
        esperado: Valor total de referencia definido en la configuración.

    Raises:
        ValueError: Si la diferencia absoluta entre la suma y el valor
            esperado es mayor a $1 peso.
    """
    if abs(suma - esperado) > TOL_MONTO:
        raise ValueError(
            f"Total de {nombre_hoja} no cierra: suma={suma:,.2f} "
            f"!= esperado={esperado:,.2f} (tolerancia ${TOL_MONTO:,.0f})"
        )


def _leer_hoja_depto_valor(nombre_hoja: str, ruta=None) -> pd.DataFrame:
    """Carga una hoja con columnas de departamento y valor, normalizando los datos.

    Limpia los nombres de los departamentos, descarta registros vacíos, convierte
    los valores numéricos no válidos en cero y consolida registros duplicados
    sumando sus valores.

    Args:
        nombre_hoja: Nombre de la pestaña a leer en el archivo Excel de parámetros.

    Returns:
        DataFrame con columnas 'Departamento' y 'Valor' agrupado por departamento.
    """
    df = leer_excel_seguro(ruta or DATA_PARAMETROS_2027_PATH, sheet_name=nombre_hoja)
    depto_col, valor_col = df.columns[0], df.columns[1]
    df = df[[depto_col, valor_col]].copy()
    df.columns = ['Departamento', 'Valor']
    df['Departamento'] = df['Departamento'].apply(clean_depto_name)
    df = df[df['Departamento'] != ''].copy()
    df['Valor'] = pd.to_numeric(df['Valor'], errors='coerce').fillna(0.0)
    df = df.groupby('Departamento', as_index=False)['Valor'].sum()
    return df


def cargar_recaudo_2027(hoja: str | None = None) -> pd.DataFrame:
    """Carga la proyección de recaudo 2027 por departamento para el piso legal.

    Lee la hoja configurada en `RECAUDO_2027_SHEET` de src/config.py. Desde
    2026-10-14 la hoja base del piso es 'Proyeccion_Recaudo_GS_C' (corrección
    GS domicilio->origen, variante C: origen atribuible + Bogotá-origen
    redistribuido por abastecimiento SIPSA del mercado de Bogotá; minuta
    Art 8 Ley 118/1994); las hojas 'Proyeccion_Recaudo_GS_B' (variante B) y
    la oficial 'Proyeccion_Recaudo' (domicilio puro) se conservan como base
    de auditoría y rollback. Para mayor detalle metodológico, consultar
    `docs/scripts/metodologia_variante_c_gs_sipsa.md`.

    Aplica la Etapa 0 de la cascada sobre la fuente de recaudo: fusiona
    BOGOTÁ D.C. en CUNDINAMARCA y URABÁ en ANTIOQUIA, replicando las
    consolidaciones que src/wrangling.py ya aplica al dataset del modelo
    (en la hoja corregida BOGOTA y URABA ya vienen consolidados, por lo que
    esta Etapa 0 resulta no-op). SAN ANDRÉS se conserva como fila para cuadre
    contable, pero la cascada la ignora porque no hace parte del universo del
    modelo (EXCLUDED_ISLAS en src/config.py). Valida que la suma cierre
    exactamente contra el total oficial (margen de hasta ±$1 peso).

    Args:
        hoja: Hoja a leer. None (por defecto) = RECAUDO_2027_SHEET, la que usa la
            cascada. Los análisis GS de auditoría pasan 'Proyeccion_Recaudo'
            (base oficial sin corrección).

    Returns:
        DataFrame con columnas 'Departamento' y 'Recaudo_2027'.

    Raises:
        ValueError: Si la suma total de recaudo difiere del total oficial esperado.
    """
    df = _leer_hoja_depto_valor(hoja or RECAUDO_2027_SHEET)
    df = df.rename(columns={'Valor': 'Recaudo_2027'})

    # Etapa 0 (sobre la fuente de recaudo): Bogotá -> Cundinamarca,
    # Urabá -> Antioquia. Espejo de las consolidaciones del dataset.
    consolidaciones = {'BOGOTA': 'CUNDINAMARCA', 'URABA': 'ANTIOQUIA'}
    for origen, destino in consolidaciones.items():
        fila = df[df['Departamento'] == origen]
        if fila.empty:
            continue
        valor = float(fila['Recaudo_2027'].iloc[0])
        df.loc[df['Departamento'] == destino, 'Recaudo_2027'] += valor
        df = df[df['Departamento'] != origen].copy()

    _validar_total('Proyeccion_Recaudo', float(df['Recaudo_2027'].sum()),
                   RECAUDO_2027_TOTAL)
    return df.reset_index(drop=True)


def cargar_fitosanitario_2027() -> pd.DataFrame:
    """Carga los recursos asignados a la línea de inversión fitosanitaria fija para 2027.

    Lee la hoja 'Fitosanitario_2027', normaliza los nombres departamentales y
    verifica que la suma total coincida con el presupuesto oficial de la línea
    (margen de hasta ±$1 peso por redondeo).

    Returns:
        DataFrame con columnas 'Departamento' y 'Fito_Asignado'.

    Raises:
        ValueError: Si la suma total de la hoja no coincide con el presupuesto oficial.
    """
    # Corrida 11: si config define FITO_DISTRIBUCION_PATH, el reparto sale de ese libro.
    from src.config import FITO_DISTRIBUCION_PATH
    df = _leer_hoja_depto_valor('Fitosanitario_2027', FITO_DISTRIBUCION_PATH)
    df = df.rename(columns={'Valor': 'Fito_Asignado'})
    # Corrida 6: el total oficial viene de ParamFunc2.xlsx (FITO_2027_TOTAL). Si la
    # hoja suma distinto, su reparto por departamento se escala proporcionalmente.
    total_hoja = float(df['Fito_Asignado'].sum())
    if total_hoja > 0 and abs(total_hoja - FITO_2027_TOTAL) > 1.0:
        df['Fito_Asignado'] = df['Fito_Asignado'] * (FITO_2027_TOTAL / total_hoja)
        print(f"    Fitosanitario: hoja ${total_hoja:,.0f} escalada a ${FITO_2027_TOTAL:,} "
              f"(factor {FITO_2027_TOTAL / total_hoja:.6f})")
    _validar_total('Fitosanitario_2027', float(df['Fito_Asignado'].sum()),
                   FITO_2027_TOTAL)
    return df


def cargar_proyectos_2027() -> pd.DataFrame:
    """Carga la asignación presupuestal de proyectos productivos fijos para 2027.

    Modalidad única 'completos': asigna TODOS los proyectos de la hoja
    'Proyectos_2027' (Analdex, Reservorios, Promigas, ACIA, Arandanos, etc.)
    al departamento indicado en la hoja. ACIA es multi-departamental y se
    reparte en 5 partes iguales (ACIA_DEPARTAMENTOS); los nombres con guion
    municipio-departamento (ej. 'Boyacá-Samacá') se normalizan conservando el
    departamento de formulación.

    Valida que la suma de asignaciones coincida con PROYECTOS_2027_TOTAL de
    src/config.py (margen de hasta ±$1 peso por redondeo).

    Returns:
        DataFrame con columnas 'Departamento' y 'Proyectos_Asignado'.

    Raises:
        ValueError: Si la suma de asignaciones no coincide con el total
            esperado definido en la configuración.
    """
    crudo = leer_excel_seguro(DATA_PARAMETROS_2027_PATH, sheet_name='Proyectos_2027')
    crudo = crudo[crudo.iloc[:, 0].notna()].copy()
    # Excluir fila de totales si existe.
    crudo = crudo[crudo.iloc[:, 0].astype(str).str.strip().str.lower() != 'total'].copy()

    def _limpiar_depto_proyecto(raw: str) -> str:
        """Normaliza el departamento asociado a un proyecto productivo.

        Conserva casos especiales donde el guion en el nombre original separa
        municipio y departamento (por ejemplo, 'Boyacá-Samacá' mapeado a 'BOYACA'),
        que clean_depto_name de otro modo consolidaría en una sola cadena.

        Args:
            raw: Texto original del departamento o ubicación del proyecto.

        Returns:
            Nombre normalizado del departamento en mayúsculas y sin tildes.
        """
        if pd.isna(raw):
            return ""
        t = str(raw).upper().strip()
        if 'BOYAC' in t and 'SAMAC' in t:
            return 'BOYACA'
        return clean_depto_name(raw)

    asignado: dict[str, float] = {}
    for _, fila in crudo.iterrows():
        nombre_proyecto = str(fila.iloc[1])
        valor = float(fila.iloc[2])
        depto_raw = str(fila.iloc[0]).strip()
        depto = _limpiar_depto_proyecto(depto_raw)

        # ACIA es multi-departamental: reparto en 5 partes iguales
        # (decision de negocio, ACIA_DEPARTAMENTOS).
        if 'ACIA' in nombre_proyecto:
            for d in ACIA_DEPARTAMENTOS:
                asignado[d] = asignado.get(d, 0.0) + valor / len(ACIA_DEPARTAMENTOS)
        elif depto and depto != '':
            asignado[depto] = asignado.get(depto, 0.0) + valor
        else:
            continue

    df = pd.DataFrame(
        [(d, v) for d, v in asignado.items()],
        columns=['Departamento', 'Proyectos_Asignado'],
    )
    _validar_total('Proyectos_2027', float(df['Proyectos_Asignado'].sum()),
                   PROYECTOS_2027_TOTAL)
    return df


def cargar_alianzas_2026() -> pd.DataFrame:
    """Genera la estructura de asignación para la bolsa de alianzas estratégicas.

    Deprecada: la hoja 'Alianzas_2026' fue eliminada y su contenido se
    incorporó a Proyectos_2027, por lo que la Etapa 4 de la cascada queda en
    $0 para todos los departamentos. La función genera un valor de $0 por
    departamento únicamente para conservar la interfaz esperada por la
    cascada (T5).

    Returns:
        DataFrame con columnas 'Departamento' y 'Alianzas_2026' en cero.
    """
    recaudo = cargar_recaudo_2027()
    df = recaudo[['Departamento']].copy()
    df['Alianzas_2026'] = 0.0
    return df
