# Capstone - perfiles y grupos

App de Python para calcular perfiles desde el Excel de respuestas y crear 6 grupos diversos.

## Ejecutar interfaz

```powershell
python app.py
```

La app abre una ventana. Por defecto intenta cargar:

```text
D:\Descargas\Capstone 2026-2 - Grupo Prof. Ricardo.xlsx
```

Tambien puedes escoger otro `.xlsx` desde el boton **Buscar archivo**.

## Ejecutar por consola

```powershell
python app.py --cli "D:\Descargas\Capstone 2026-2 - Grupo Prof. Ricardo.xlsx"
```

## Logica usada

- Cada bloque de 8 preguntas corresponde a un perfil:
  - Preguntas 1-8: Desarrollador
  - Preguntas 9-16: Implementador
  - Preguntas 17-24: Clarificador
  - Preguntas 25-32: Ideador
- Cada `Si` suma 1 punto. El porcentaje del perfil es `puntos / 8 * 100`.
- La prioridad de una persona es el perfil con mayor porcentaje.
- Si hay empate o la persona es integradora, el tipo usado para agrupar se escoge segun el perfil menos representado en el curso.
- Integrador se puede calcular de dos formas desde la interfaz:
  - Los 4 perfiles superan el umbral.
  - El promedio total supera el umbral.
- Para 20 personas crea 6 grupos: 2 grupos de 4 y 4 grupos de 3.
