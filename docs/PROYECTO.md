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

## Decisiones (10/12/2026, 2ª ronda)
- Plazo objetivo durante el piloto: **30 días para todas las prioridades** → plantilla v0.2.
- Los informes de texto **sí se pueden extraer y desidentificar** → `tools/desidentificador.html` (sin conexión) + `docs/PROMPT_EXTRACCION_AP.md`.
- Piloto de **2 semanas** → `docs/piloto/` (protocolo, 10 casos sintéticos y clave de respuestas).

## Decisiones (10/12/2026, 3ª ronda)
- Umbrales aceptados: kappa ≥ 0,8 (AP y riesgo), mediana ≤ 2 min por episodio y 0 identificadores tras la revisión humana.
- El piloto **empieza hoy, 10/12/2026**; cierre el 23/12/2026. Calendario: `docs/CUADERNO_DE_RUTA.md`.

## Decisiones (10/12/2026, 4ª ronda · petición del jefe de servicio)
- **Módulo de instilaciones (v0.3)**, en uso desde el 07/01/2027:
  - hoja Instilaciones enlazada con cada episodio (AP y riesgo);
  - calendario de BCG según la propuesta EAU (inducción + SWOG, 1 o 3 años);
  - MMC con el esquema que fije el servicio;
  - cumplimiento y «BCG adecuado» (FDA 2018/IBCG);
  - alertas de coherencia entre riesgo y fármaco.
- La gestión la lleva **enfermería de urología**.
- Para el paciente: ficha-calendario **sin nombre** (se escribe a mano) y hoja informativa de BCG o MMC, en borrador para validar.

## Pendiente de decidir
1. Plazos diferenciados por prioridad cuando acabe el piloto (ahora 30 días para todas).
2. Estándares del servicio para cada indicador (columna D del Panel).
3. Verificar las reglas (re-RTU, grupos de riesgo, fulguración y vigilancia) contra el texto completo de la guía EAU NMIBC 2026.
4. Qué herramienta de IA autoriza el DPD para informes desidentificados.
5. Validar los esquemas de BCG, definir el de MMC y completar las hojas para el paciente (con enfermería, antes del 23/12).

