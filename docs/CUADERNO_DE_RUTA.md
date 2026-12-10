# Cuaderno de ruta · Registro CVNMI y lista de RTU vesical

Servicio de Urología · Inicio: jueves 10/12/2026 · Versión de la plantilla: v0.2

**Objetivo:** saber qué hacemos con el cáncer de vejiga no músculo-invasivo, mejorarlo y reducir la lista de RTU (más de 50 pacientes) con el apoyo de herramientas de IA, respetando la protección de datos.

**Criterios para seguir tras el piloto (aceptados el 10/12/2026):** kappa ≥ 0,8 en las variables de AP y riesgo · mediana ≤ 2 minutos por episodio · 0 identificadores tras la revisión humana.

---

## Visión general

| Fase | Fechas | Qué se consigue |
|---|---|---|
| **0 · Piloto** | 10/12 – 23/12/2026 | Plantilla probada, equipo entrenado y **foto de la lista actual** |
| **1 · Registro real** | 07/01 – 31/03/2027 | Todas las indicaciones nuevas de RTU registradas, con un panel mensual |
| **2 · Primera auditoría** | Abril 2027 | Informe de 3 meses y 3 acciones de mejora elegidas |
| **3 · Mejora** | Abril – junio 2027 | Aplicación de las acciones (consulta de fulguración, criterios de re-RTU, instilación inmediata…) |
| **4 · Reauditoría** | Julio – septiembre 2027 | Comprobar si mejoró: cierre del primer ciclo |
| **5 · Ampliación** | Cuando haya datos | Incorporar los datos retrospectivos y comunicar los resultados (guía SQUIRE 2.0) |

---

## FASE 0 · Piloto (2 semanas)

### Semana 1 · Ensayo con casos sintéticos

**Jueves 10/12 (HOY)**
- ☐ Crear una carpeta en la red del hospital con acceso restringido, por ejemplo `Urología/Registro_CVNMI/`.
- ☐ Guardar `CLAVES_UV_plantilla.xlsx` como `CLAVES_UV.xlsx`, **aparte** del registro y protegido con contraseña (Archivo → Información → Proteger libro). Solo tienen la contraseña los registradores.
- ☐ Norma para todos: **antes de registrar a un paciente, buscar su NHC en la hoja BUSCAR de CLAVES_UV**. Si ya existe, se usa el mismo código; si es nuevo, se da de alta.
- ☐ Copia de seguridad semanal de `CLAVES_UV.xlsx` en otra carpeta restringida. Responsable: ADJ1.
- ☐ Guardar en la carpeta la plantilla `Registro_CVNMI_v0.2.xlsx` sin tocarla: es la plantilla maestra.
- ☐ Elegir a los dos registradores del doble registro: 1 adjunto + 1 residente.
- ☐ Enviar un correo al **Delegado de Protección de Datos**: registro de calidad seudonimizado y uso de IA con informes desidentificados. ¿Qué herramienta está autorizada?
- ☐ Consultar a la **secretaría del CEIm**: ¿necesita evaluación como proyecto de mejora de calidad con intención de publicar?

**Viernes 11/12**
- ☐ Sesión de 30 minutos con todo el equipo: hoja LEEME, diccionario, fila de ejemplo y privacidad. Repartir `casos_sinteticos.docx` (sin la clave).
- ☐ Cada registrador crea su copia (`PRUEBA_ADJ1.xlsx`, `PRUEBA_R3.xlsx`) y registra los **casos 1-5**, anotando los minutos de cada caso.

**Lunes 14/12**
- ☐ Registrar los **casos 6-10**.
- ☐ El residente pasa los 9 informes por `desidentificador.html` y por el prompt de extracción. Son casos ficticios, así que se puede usar cualquier herramienta de IA. Apuntar los errores.

**Martes 15/12**
- ☐ **Enviar a Claude** las dos copias de prueba, los tiempos y los errores de la IA.
- ☐ Claude devuelve: kappa por variable, aciertos frente a la clave, tiempo mediano y propuestas de cambio (plantilla v0.3).

### Semana 2 · Foto de la lista actual y casos reales

**Miércoles 16/12**
- ☐ Revisar en 20 minutos las discordancias y los cambios propuestos. Usar la plantilla v0.3 si la hay.
- ☐ Crear el registro real: copia de la plantilla maestra llamada `Registro_CVNMI_REAL.xlsx`.

**Miércoles 16/12 – martes 22/12**
- ☐ **Registrar a los pacientes que ya están en lista de espera de RTU** (unos 50), con su fecha real de indicación. Repartidos entre 4-5 personas son unos 20 minutos por persona.
  → Esto da la **primera foto**: cuántos están fuera de plazo, qué prioridad tienen y cuántos podrían resolverse en consulta en lugar de en quirófano.
- ☐ Registrar también cada indicación nueva de RTU desde el primer día.
- ☐ A la IA solo se envía el **Panel** (datos agregados), nunca filas individuales, hasta que responda el DPD.

**Miércoles 23/12 · Cierre del piloto**
- ☐ Sesión de 30 minutos: resultados del piloto y foto de la lista.
- ☐ Decidir si se sigue, con los criterios aceptados (kappa ≥ 0,8 · ≤ 2 minutos · 0 fugas de identificadores).
- ☐ Revisar con **enfermería de urología** el módulo de instilaciones (plantilla v0.3):
  - validar los esquemas de BCG;
  - definir el esquema de MMC (hoja Listas, celdas AH3 y AH4);
  - completar los [corchetes] de las hojas informativas para el paciente;
  - decidir quién crea el plan y quién imprime la ficha.
- ☐ **Primera acción inmediata:** revisar en sesión a los pacientes marcados «Valorar consulta» y decidir cuáles salen del quirófano.

---

## FASE 1 · Registro real (enero – marzo 2027)
- ☐ **Desde el 07/01/2027 se usa la plantilla v0.3**, que añade el módulo de instilaciones. Se copian a ella los datos de la v0.2.
- ☐ Registro continuo: cada indicación nueva, cada RTU, cada informe de AP y cada cistoscopia o instilación.
- ☐ Cada indicación de BCG o MMC: se crea un plan en la hoja Instilaciones, se imprime la ficha del paciente y se le entrega junto con su hoja informativa.
- ☐ **Primer lunes de cada mes:** un adjunto revisa la calidad del dato (celdas vacías, riesgo sin validar) durante 15 minutos.
- ☐ **Corte mensual:** enviar el Panel a Claude, que devuelve un informe breve con tendencias y alertas.
- ☐ Fijar los **estándares del servicio** de cada indicador (columna D del Panel) antes del 31/01/2027, antes de ver los resultados de la auditoría.
- ☐ Verificar las reglas automáticas contra el texto completo de la **guía EAU NMIBC 2026**.
- ☐ Con el visto bueno del DPD: empezar a extraer los informes de AP reales con IA (desidentificador, revisión humana y prompt).
- ☐ Usar las discordancias entre la IA o la regla y el urólogo como casos para las sesiones docentes de residentes.

## FASE 2 · Primera auditoría (abril 2027)
- ☐ Informe de 3 meses: lista, tiempos, calidad de la RTU, riesgo y descarga del quirófano.
- ☐ Elegir **3 acciones de mejora**, como máximo, con su responsable y su indicador. Ejemplos:
  - un circuito de fulguración o quimioablación en consulta para las recidivas pequeñas de bajo grado;
  - un checklist de RTU: detrusor, instilación inmediata y descripción del tumor;
  - criterios explícitos de re-RTU.

## FASE 3 · Mejora (abril – junio 2027)
- ☐ Aplicar las acciones y seguir registrando igual: la herramienta no se cambia en mitad del ciclo.

## FASE 4 · Reauditoría (julio – septiembre 2027)
- ☐ Comparar el antes y el después con los mismos indicadores. Cierre del primer ciclo de auditoría.
- ☐ Decidir los plazos diferenciados por prioridad que sustituyen a los 30 días del piloto.

## FASE 5 · Ampliación
- ☐ Incorporar los datos retrospectivos en la misma plantilla, con `Origen datos = Retrospectivo`.
- ☐ Redactar una comunicación o artículo de mejora de calidad (guía SQUIRE 2.0), si el CEIm lo permite.

---

## Qué hace Claude en cada momento
| Cuándo | Qué le das | Qué te devuelve |
|---|---|---|
| 15/12 | Dos copias de prueba, tiempos y errores de la IA | Concordancia, aciertos y plantilla v0.3 |
| 23/12 | Panel (datos agregados) | Informe de la foto de la lista |
| Mensual | Panel | Informe mensual con tendencias y alertas |
| Abril 2027 | Panel o exportación seudonimizada, si el DPD lo autoriza | Informe de auditoría y propuesta de acciones |
| Siempre | Dudas de diseño, estadística o redacción | Respuesta con evidencia y nivel de recomendación |

**Regla de oro:** a Claude nunca le llegan el archivo `CLAVES_UV.xlsx`, ni nombres, ni NHC.
