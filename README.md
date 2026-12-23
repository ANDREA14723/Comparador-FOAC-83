# Trazabilidad mes a mes del FO-AC-83

Aplicación en Python y Streamlit que compara los FO-AC-83 (reporte de personal) de varios meses, sigue a cada persona y cada cargo, y genera alertas y un reporte en Excel.

## Cómo abrirla

- **Mac:** doble clic en `Abrir_app_MAC.command`
- **Windows:** doble clic en `Abrir_app_WINDOWS.bat`
- **Terminal:**

```
pip install -r requirements.txt
streamlit run app.py
```

## Archivos

- `app.py`: pantalla de la aplicación
- `foac83.py`: lectura del formato, trazabilidad, alertas y Excel

## Datos personales

Los FO-AC-83 traen cédulas y datos de salud. **No se suben a este repositorio.** La aplicación los procesa en el computador donde se ejecuta.
