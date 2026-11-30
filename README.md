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

## Resumen anual / varios períodos (Galicia)

En la app seleccioná el banco **Galicia** y elegí el modo **"Resumen anual / varios períodos (Excel)"**; subí juntos los Excel mensuales
que genera el modo mensual para Galicia. La app:

1. Ordena los resúmenes por fecha de cierre y controla saldos (continuidad entre meses, duplicados).
2. Clasifica cada movimiento en las columnas de la planilla contable (DATOS CUENTAS / EXTRACTO / resumen / Hoja1).
3. Permite, antes de generar, identificar CUITs o razones sociales (socios, empresas, cuentas propias) y
   reasignar movimientos dudosos a otra columna o a una columna nueva.
4. La configuración (identificados + asignaciones + datos de la cuenta) se puede guardar en `.json` y reutilizar.

Reglas: transferencias a terceros con total > $1.000.000 en el rango tienen columna propia (el resto va a OTROS);
créditos sin regla generan su propia columna. Lógica en `galicia_anual.py`, interfaz en `galicia_anual_app.py`.
