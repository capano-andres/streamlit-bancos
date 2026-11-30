# 🏦 Movimientos Bancos - Streamlit

Herramienta para procesar extractos bancarios PDF y generar reportes Excel.

## Requisitos

- Python 3.10+

## Instalación y ejecución (Windows - PowerShell)

### 1. Habilitar ejecución de scripts en PowerShell (solo la primera vez)

```powershell
Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy RemoteSigned
```

### 2. Crear entorno virtual

```powershell
python -m venv venv
```

### 3. Activar entorno virtual

```powershell
.\venv\Scripts\Activate
```

### 4. Instalar dependencias

```powershell
pip install -r requirements.txt
```

### 5. Ejecutar la aplicación

```powershell
streamlit run app.py
```

---

## Uso posterior (ya teniendo el venv creado)

```powershell
.\venv\Scripts\Activate
streamlit run app.py
```

---

## Resumen anual / varios períodos (Galicia, Credicoop)

En la app seleccioná el banco **Galicia** o **Credicoop** y elegí el modo **"Resumen anual / varios períodos (Excel)"**;
subí juntos los Excel mensuales que genera el modo mensual de ese banco. La app:

1. Ordena los resúmenes por fecha de cierre y controla saldos (continuidad entre meses, duplicados).
2. Clasifica cada movimiento en las columnas de la planilla contable (DATOS CUENTAS / EXTRACTO / resumen).
3. Permite, antes de generar, identificar CUITs o razones sociales (socios, empresas, cuentas propias) y
   reasignar movimientos dudosos a otra columna o a una columna nueva.
4. La configuración (identificados + asignaciones + datos de la cuenta) se puede guardar en `.json` y reutilizar.

Hojas de detalle: las transferencias de/a terceros van a una sola columna por lado y se despliegan (una fila por
contraparte y una columna por mes) en la hoja **TERCEROS**; las liquidaciones de tarjetas (Credicoop/Prisma) se
despliegan por marca en la hoja **TARJETAS**. Cada tabla tiene una fila CONTROL contra el EXTRACTO que debe dar 0.
Opcionalmente, los terceros que superen un monto configurable pueden tener columna propia en el resumen.

Créditos sin regla generan su propia columna. Lógica en `galicia_anual.py` (reglas generales + reglas por banco en
`REGLAS_BANCO`), interfaz en `galicia_anual_app.py`.

**Agregar meses a un anual generado por la app:** el anual incluye la hoja **MOVIMIENTOS** (un renglón por
movimiento, con la columna del EXTRACTO donde quedó) y una hoja oculta `_APP` con los saldos de cada período, los
datos de la cuenta y la configuración del cliente. Para agregar un mes, subí ese anual en "Anual generado por la app"
junto con el Excel mensual nuevo: la app reconstruye los meses anteriores desde MOVIMIENTOS (respetando las
correcciones que se hayan hecho en su columna "COLUMNA EXTRACTO"), clasifica el mes nuevo con el mismo criterio y
regenera el anual completo. Lo modificado a mano en el EXTRACTO o en la hoja del año se pierde al regenerar.

## Completar mes en planilla anual (Galicia, Credicoop)

Para planillas anuales ya armadas (hechas a mano, con los 12 bloques de meses en la hoja EXTRACTO): elegí el modo
**"Completar mes en planilla anual"**, subí la planilla y el/los Excel mensuales a cargar. La app escribe los importes
sólo en el bloque de ese mes (no toca nada más: otros meses, hoja del año, formato) y controla que el saldo de la
planilla al inicio del mes coincida con el saldo inicial del extracto.

Cada movimiento se clasifica en las columnas de ese cliente, en este orden: memoria del cliente (por CUIT de la
contraparte o por concepto) → nombre de columna que aparece en la descripción (ej. EDENOR, o NATURGY → GAS) → reglas
generales mapeadas a los encabezados → si no hay nada, se pregunta. Lo que se confirma queda guardado en
`memoria_clientes/<CUIT>.json` (ignorado por git; se puede descargar/cargar para usarlo en otra PC). La primera vez,
subiendo los Excel mensuales de meses ya cargados, la app aprende el criterio comparándolos con la planilla.

Si una columna tiene más importes que filas libres en el bloque, los últimos se cargan como fórmula de suma en la
última fila (no se insertan filas para no romper las fórmulas de la hoja del año). Lógica en `completar_mes.py`,
interfaz en `completar_mes_app.py`.
