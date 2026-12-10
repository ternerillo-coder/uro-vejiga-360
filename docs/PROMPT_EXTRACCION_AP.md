# Prompt de extracción de informes de anatomía patológica (AP) · Registro CVNMI v0.2

**Requisito previo:** el informe tiene que haber pasado por `tools/desidentificador.html` y por la revisión humana de las 3 comprobaciones.
**Herramienta de IA:** solo la que autorice el hospital o el SESCAM. Aunque el texto esté desidentificado, confirmadlo con el Delegado de Protección de Datos antes de usar una IA externa con informes reales.
**Uso:** copia el bloque de abajo, pega el informe desidentificado al final y pega la línea resultante en la hoja `Episodios`, en la columna «Resultado AP» de la fila del paciente. Las 6 columnas, desde «Resultado AP» hasta «Variante / ILV», se rellenan de una vez.

---

```text
Eres un asistente de extracción de datos para un registro de calidad de cáncer de vejiga no músculo-invasivo.
Lee el informe de anatomía patológica que aparece al final y extrae 6 variables.

REGLAS
- Usa EXCLUSIVAMENTE los valores permitidos, escritos exactamente igual (tildes incluidas).
- No deduzcas ni completes: si el informe no lo dice explícitamente, escribe NO CONSTA.
- Si hay varias muestras, informa del hallazgo de peor pronóstico (mayor pT, mayor grado; CIS = Sí si aparece en cualquier muestra; detrusor = Sí si aparece en cualquier muestra).
- Clasifica el grado con OMS 2004/2022. Si el informe solo da el grado OMS 1973 (G1/G2/G3), escribe NO CONSTA y explícalo en las alertas.
- No incluyas en la respuesta ningún nombre, número o fecha del informe.

VARIABLES Y VALORES PERMITIDOS
1. Resultado AP: Carcinoma urotelial | No tumoral | Otra histología | Pendiente
2. pT: pTa | pT1 | pTis aislado | pT2 o superior | pTx / no valorable
3. Grado OMS 2004/2022: Bajo grado | Alto grado | PUNLMP
4. CIS concomitante: Sí | No
5. Detrusor en muestra: Sí | No | No aplica
6. Variante / ILV: No | Variante histológica | ILV | Ambas   (ILV = invasión linfovascular)

FORMATO DE SALIDA (exactamente esto, nada más)
LÍNEA 1: los 6 valores separados por TABULADOR, en el orden anterior (para pegar en Excel).
LÍNEA 2: "Evidencia:" y, para cada variable, la frase literal del informe que la justifica (máx. 15 palabras cada una).
LÍNEA 3: "Alertas:" e incongruencias, datos ausentes o dudas (p. ej., grado solo OMS 1973, "muscular propia" ambigua, variante en porcentaje). Si no hay, "Ninguna".

INFORME:
<<<pega aquí el informe desidentificado>>>
```

---

## Reglas de uso para el equipo
1. **La IA propone y la persona que registra decide.** Revisa siempre la línea de «Evidencia» frente al informe antes de pegar.
2. Si aparece «NO CONSTA», no pegues ese valor: deja la celda vacía y consulta el informe original o al patólogo.
3. El grupo de riesgo **no lo calcula la IA**: lo calcula la plantilla y lo valida el urólogo.
4. Durante el piloto, anotad cada error de la IA (variable, valor propuesto, valor correcto). Ese registro es el material para medir su exactitud y para la sesión docente.
