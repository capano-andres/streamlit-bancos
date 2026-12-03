# Notas para continuar (estado al 03/12/2026)

## Arrancar en otra PC
1. `git pull` en la carpeta `streamlit-bancos`.
2. Copiar a mano (NO están en GitHub, nunca se suben):
   - `.streamlit/secrets.toml` (lista de clientes del estudio).
   - `ejemplos_pdf/` (PDFs de prueba de clientes).
3. Levantar la app: `.\venv\Scripts\Activate` y `streamlit run app.py`
   (si no existe el venv: `python -m venv venv` y `pip install -r requirements.txt`).

## Hecho
1. **Imagen de ejemplo por formato**: desplegable "¿Cómo es este formato?" debajo del selector de banco.
   Generar: poner el PDF en `ejemplos_pdf/` con el nombre de la opción del selector
   (ej. `Macro (Formato 3).pdf`) y correr `python formatos_ejemplo.py`; revisar la imagen antes de subirla.
   Hechas: Galicia, Galicia Más, MercadoPago, Santander Rio, Credicoop.
2. **Resumen anual + Completar mes**: Galicia, Galicia Más, Credicoop, Credicoop (Formato 2), MercadoPago,
   Santander Rio (MercadoPago y Santander probados con 10 meses reales: control 0 y saldo = banco).
3. **Pesos y USD** (MercadoPago, Santander, Galicia Más): una hoja por cuenta en el mensual y un anual por
   cuenta (selector). En la cuenta USD lo que entra es compra de dólares y lo que sale, venta.
   Credicoop trae una sola cuenta.
4. **PDF directo** en el anual y en Completar mes (también Excel, se pueden mezclar). Cada PDF se lee una vez
   por sesión; el Excel anual se genera con el botón "Generar Excel anual". Probado en el hosting.
5. **PDF que es imagen** (escaneado / "Imprimir como PDF"): aviso en el front y ese mes queda en 0.
6. **Completar mes**: cada movimiento va al mes de SU FECHA; en meses con importes se agregan sólo los
   faltantes (o se reemplazan los meses elegidos); control de saldo al cierre de cada mes.
7. Correcciones: período del mensual de Santander, transferencia USD de MercadoPago, aviso falso de
   duplicados (dos resúmenes que cierran en el mismo mes), avisos falsos al agregar meses a un anual de la app.
8. Se quitó "Santander Rio (Prueba)"; el modo se llama "Resumen anual / varios períodos (PDF o Excel)".

## Pendiente
- Imagen de **Credicoop (Formato 2)** (falta un PDF de ese formato).
- Seguir 1 a 1 con el resto de los formatos del selector (Macro, ICBC, BBVA, Nación, Provincia, Patagonia,
  Supervielle, etc.): imagen de ejemplo y, si corresponde, anual con varios meses de prueba
  (avisar si trae cuenta en dólares).

## Criterios acordados
- Siempre manda la fecha del movimiento, no el mes de cierre del resumen.
- El repositorio es público: nunca subir PDFs, Excels de clientes, CUITs reales ni `secrets.toml`.
- Por cada formato nuevo: control de saldos del mensual en 0, saldo S/BCO del anual igual al del banco,
  Excel sin errores de fórmula y la clasificación de Galicia sin cambios.
