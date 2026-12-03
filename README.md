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

## Resumen anual / varios períodos (Galicia, Galicia Más, Credicoop, MercadoPago, Santander Rio)

En la app seleccioná el banco y elegí el modo **"Resumen anual / varios períodos (PDF o Excel)"**; subí juntos los
PDF tal como los descarga el banco o los Excel mensuales que genera el modo mensual (se pueden mezclar). Los
resúmenes con cuentas en pesos y dólares generan un anual por cuenta. La app:

1. Asigna cada movimiento al mes de su fecha y controla saldos (continuidad entre meses, duplicados, PDF que son
   imagen: ese mes queda en 0 y se avisa).
2. Clasifica cada movimiento en las columnas de la planilla contable (DATOS CUENTAS / MOVIMIENTOS / resumen).
3. Permite, antes de generar, identificar CUITs o razones sociales (socios, empresas, cuentas propias) y
   reasignar movimientos a revisar a otra columna o a una columna nueva.
4. El anual generado guarda la configuración (identificados + asignaciones + datos de la cuenta): para seguir con
   el cliente se sube en "Anual generado por la app".

Hojas de detalle: las transferencias de/a terceros van a una sola columna por lado y se despliegan (una fila por
contraparte y una columna por mes) en la hoja **TERCEROS**; las liquidaciones de tarjetas (Credicoop/Prisma) se
despliegan por marca en la hoja **TARJETAS**. Cada tabla tiene una fila CONTROL contra MOVIMIENTOS que debe dar 0.
Opcionalmente, los terceros que superen un monto configurable pueden tener columna propia en el resumen.

Créditos sin regla generan su propia columna. Lógica en `galicia_anual.py` (reglas generales + reglas por banco en
`REGLAS_BANCO`), interfaz en `galicia_anual_app.py`.

**Ejercicio (año calendario o no):** en el paso 1 se indica el **cierre del ejercicio** (por defecto, 31/12 del año
del último resumen). El ejercicio son los 12 meses que terminan en ese mes: por ejemplo, cierre 31/10/2026 = noviembre
2025 a octubre 2026, y la hoja del año se llama "2025-2026" (o "2026" si es año calendario). Los meses del ejercicio
sin resumen se cargan en 0 arrastrando el saldo; cuando se sube ese mes, reemplaza al vacío.

**Banco de cada transferencia:** se detecta por el CBU/CVU de la descripción. Los 3 primeros dígitos del CBU son
el código de entidad del BCRA (072 Santander, 017 BBVA, 007 Galicia, 191 Credicoop...); los CVU empiezan con 000 y
los dígitos 5 a 8 son el código de la billetera (0031 Mercado Pago, 0079 Ualá, 0761 Personal Pay; las demás salen
como "BILLETERA (PSP xxxx)"). Sin CBU se usan pistas del texto y, si no hay ninguna, el banco de la cuenta (queda en
"Movimientos a revisar"). El banco figura en MOVIMIENTOS y en TERCEROS, y en TRANSFERENCIA PROPIA aparece una
columna sólo por cada banco/billetera que efectivamente se usó.

**Hoja MOVIMIENTOS:** un renglón por movimiento con su columna ("COLUMNA EXTRACTO", con lista desplegable).
La hoja del año suma directo desde MOVIMIENTOS por mes y columna, así que si cambiás la columna de un movimiento
los totales y saldos se actualizan al instante en Excel. (Ya no se genera la hoja EXTRACTO.)

**Agregar meses a un anual generado por la app:** el anual incluye la hoja **MOVIMIENTOS** y una hoja oculta `_APP` con los saldos de cada período, los
datos de la cuenta y la configuración del cliente. Para agregar un mes, subí ese anual en "Anual generado por la app"
junto con el Excel mensual nuevo: la app reconstruye los meses anteriores desde MOVIMIENTOS (respetando las
correcciones que se hayan hecho en su columna "COLUMNA EXTRACTO"), clasifica el mes nuevo con el mismo criterio y
regenera el anual completo. Lo modificado a mano en la hoja del año se pierde al regenerar.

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

## Clientes del estudio (lista privada)

En el resumen anual, las transferencias recibidas de / enviadas a clientes del estudio van a una columna propia por
cliente (por CUIT; si la descripción no trae CUIT, por nombre completo y queda para revisar). El titular del anual
no se toma como cliente (sus transferencias siguen siendo propias).

La lista **no está en el repositorio** (es público). Se configura como secreto de Streamlit:

- **En la PC:** archivo `.streamlit/secrets.toml` (excluido de git) con:
  ```toml
  clientes_estudio = '''
  NOMBRE DEL CLIENTE;20-12345678-9
  OTRO CLIENTE S.A.;30-12345678-9
  '''
  ```
- **En Streamlit Cloud:** en la app, *Settings → Secrets*, pegar el mismo contenido y guardar.

Si no hay lista configurada, la app funciona igual (sin esas columnas).
