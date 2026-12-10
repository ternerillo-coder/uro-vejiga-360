# Proyecto: auditoría de CVNMI y lista de RTU vesical con apoyo de IA

Cuaderno de decisiones. Se actualiza en cada iteración.

## Decisiones tomadas (10/12/2026)
| Tema | Decisión |
|---|---|
| Diseño | Registro **prospectivo** desde ahora; retrospectivo incorporable después (campo `Origen datos`). |
| Herramienta | Excel con plantilla cerrada (`registro/Registro_CVNMI_v0.1.xlsx`). Generador: `tools/build_registro.py`. |
| Inclusión | Toda indicación de RTU vesical (con sospecha o diagnóstico). |
| Quién registra | 2 adjuntos + residentes. Debe ser rápido, visual y práctico. |
| Papel de la IA | Panel y análisis · riesgo EAU y priorización (con validación humana) · extracción de informes desidentificados · docencia crítica sobre IA. |
| Recursos alternativos al quirófano | Cistoscopia flexible, fulguración en consulta, quimioablación. |

## Privacidad
- Datos **seudonimizados** (UV-0001…). La tabla de claves que enlaza el código con el NHC se guarda fuera del libro, en la red del hospital y con acceso restringido.
- A la IA solo se envían exportaciones sin tabla de claves o datos agregados.
- Pendiente: comunicación al DPD del SESCAM y decidir si se tramita ante el CEIm, necesario si se quiere publicar.

## Pendiente de decidir
1. Plazos objetivo por prioridad (ahora provisionales: 14 / 30 / 60 días; **no proceden de ninguna guía**).
2. Estándares del servicio para cada indicador (columna D del Panel).
3. Verificar las reglas (re-RTU, grupos de riesgo, fulguración y vigilancia) contra el texto completo de la guía EAU NMIBC 2026.
4. Circuito de extracción de informes de AP: cómo desidentificarlos antes de pasarlos a la IA.
5. Prueba piloto: 2 semanas, concordancia entre registradores (doble registro de 10 casos).
