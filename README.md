# E060 Acero — Manuel

Aplicación educativa de Streamlit que carga `E060_Acero_Manuel.xlsx` como única fuente para parámetros, fórmulas, unidades, referencias y trazabilidad.

> Herramienta educativa. No apta para diseño estructural. Los valores deben verificarse contra la Norma E.060 vigente.

## Ejecutar

```bash
python -m pip install -r requirements.txt
streamlit run app.py
```

Mantenga el archivo `E060_Acero_Manuel.xlsx` en la misma carpeta que `app.py`.

## Pruebas

```bash
python tests.py
```

Las pruebas reproducen los cinco casos de la hoja `VALIDACION` y comprueban que una barra sin diámetro nominal respaldado se reporte como `NO VERIFICADO`.
