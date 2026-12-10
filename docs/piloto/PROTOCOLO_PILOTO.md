# Protocolo del piloto · Registro CVNMI v0.2 (2 semanas)

## Objetivo
Comprobar antes de empezar con pacientes reales que la plantilla es **rápida, comprensible y fiable** entre registradores, y que el circuito de desidentificación y extracción con IA funciona.

## Participantes
2 adjuntos (ADJ1, ADJ2) y los residentes que vayan a registrar (R1–R5).

## Calendario
| Día | Tarea | Quién |
|---|---|---|
| 1 | Sesión de 30 min: LEEME, diccionario, el caso de ejemplo y las normas de privacidad | Todos |
| 1–5 | **Doble registro ciego** de los 10 casos sintéticos (`casos_sinteticos.md`), cada uno en su propia copia del Excel, cronometrando cada caso | 1 adjunto + 1 residente (mínimo) |
| 1–5 | Pasar los 9 informes de AP por el desidentificador y el prompt de extracción. Anotar los errores de cada paso | El mismo residente |
| 6 | Enviar las dos copias del Excel (solo con casos sintéticos) para el análisis de concordancia | Coordinador |
| 6–10 | **Registro en paralelo de casos reales**: cada indicación nueva de RTU se registra en el Excel. Solo seudonimizado; la tabla de claves se guarda aparte | Todos |
| 10 | Sesión de cierre: resultados, cambios en la plantilla (v0.3) y decisión de seguir o no | Todos |

## Qué se mide
| Indicador | Cómo | Criterio para seguir (propuesto, a consensuar) |
|---|---|---|
| Tiempo por episodio | Minutos anotados | Mediana ≤ 2 min, ya con práctica |
| Concordancia entre registradores | Kappa de Cohen por variable (lo calcula Claude a partir de las dos copias) | Kappa ≥ 0,8 en las variables de AP y riesgo. Las que queden por debajo se redefinen en el diccionario |
| Concordancia con la clave | % de aciertos por variable | — (sirve para la formación) |
| Exactitud de la extracción con IA | Aciertos sobre 9 informes × 6 variables | Ningún error en pT, grado o CIS, que son críticos |
| Desidentificación | Identificadores que quedan tras la herramienta automática y tras la revisión humana | **0 identificadores tras la revisión humana** |
| Usabilidad | 3 preguntas: ¿qué campo sobra?, ¿qué falta?, ¿qué confunde? | — |

**Umbrales aceptados el 10/12/2026**, antes de ver los resultados. Son una decisión del servicio, no un estándar publicado. Calendario detallado: `CUADERNO_DE_RUTA`.

## Privacidad durante el piloto
- Los días 1–5 solo se usan casos sintéticos.
- Los días 6–10 se usan casos reales **seudonimizados**. El Excel y la tabla de claves se guardan en una carpeta de red del hospital con acceso restringido, nunca en el correo personal ni en una nube particular.
- A la IA no se envía nada real hasta tener la respuesta del DPD sobre qué herramienta usar.
