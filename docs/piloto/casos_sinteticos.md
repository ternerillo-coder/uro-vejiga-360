# Piloto · 10 casos sintéticos

## Antes de empezar: ¿para qué sirve esto?

**Estos casos NO van a la base de datos real.** Son pacientes inventados para ensayar, igual que el simulador antes de operar con el robot.

**Sirven para cuatro cosas:**

1. **Aprender** a rellenar la plantilla y ver cuánto se tarda.
2. **Comprobar que todos rellenamos igual.** Dos personas registran los mismos casos por separado; si no coinciden, la variable está mal definida y la corregimos.
3. **Comprobar que el Excel calcula bien** el riesgo EAU y la re-RTU, porque conocemos la respuesta correcta (la clave).
4. **Probar la IA sin riesgo:** los informes llevan nombres y NHC falsos para ver si el desidentificador los borra y si la IA extrae bien pT, grado y CIS.

**Cómo se hace:**

1. Haz una **copia** de la plantilla vacía y llámala `PRUEBA_` más tu código (por ejemplo `PRUEBA_R3.xlsx`).
2. Registra los 10 casos en tu copia como si fueran reales. Usa los códigos UV-9001 a UV-9010, reservados para la prueba.
3. Envía tu copia al coordinador. Se compara con la del otro registrador y con la clave.
4. **La copia de prueba se descarta.** Los pacientes reales empiezan en la plantilla limpia, desde UV-0001.

---

> **Todos los casos son ficticios.** Los nombres, NHC, DNI y teléfonos son inventados y están puestos **a propósito** para entrenar la desidentificación.
> Instrucciones: cada registrador (un adjunto y un residente) registra los 10 casos **por separado**, sin hablar entre sí, en su propia copia de `Registro_CVNMI_v0.2.xlsx`. Apuntad los minutos que tardáis en cada caso. La clave de respuestas está en `clave_respuestas.md`: **no la abráis hasta terminar**.
> Paso de IA: pasad cada informe de AP por `tools/desidentificador.html` y luego por el prompt de `docs/PROMPT_EXTRACCION_AP.md`. Comparad el resultado con lo que habéis registrado a mano.

---

## Caso 1 · UV-9001
**Indicación (consulta, 02/11/2026).** Hombre, nacido en 1958, exfumador. Hematuria macroscópica. Cistoscopia flexible: tumor papilar único de 2 cm en la cara lateral derecha. Citología negativa. Se incluye en lista de RTU.

**RTU (20/11/2026).** Resección en bloque con luz blanca, completa. Se administra mitomicina en postoperatorio inmediato. Sin incidencias.

**Informe de AP**
```
Paciente: Juan Ejemplo Ficticio      NHC: 9900101
Fecha de nacimiento: 14/03/1958
Médico solicitante: Dra. Laura Inventada
Nº biopsia: B26-04411
DIAGNÓSTICO: Vejiga, RTU: carcinoma urotelial papilar no invasivo de bajo grado (OMS 2022), pTa.
Se identifica muscular propia (detrusor) libre de tumor. No se observa carcinoma in situ. Sin invasión linfovascular.
Firmado: Dr. Pedro Supuesto
```

## Caso 2 · UV-9002
**Indicación (03/11/2026).** Hombre, nacido en 1952, fumador activo. Hematuria con coágulos. La ecografía muestra una masa vesical. Cistoscopia: lesión única, sésil, de unos 4 cm, en la pared posterior. Citología positiva para alto grado.

**RTU (12/11/2026).** Resección convencional completa. Sin instilación inmediata por sospecha de lesión infiltrante profunda.

**Informe de AP**
```
Paciente: Antonio Prueba Sintético    NHC: 9900102   DNI: 00000000T
DIAGNÓSTICO: carcinoma urotelial de alto grado con invasión de lámina propia (pT1).
Muscular propia presente, sin infiltración tumoral. No se identifica CIS. No se observa invasión linfovascular ni variantes histológicas.
Tfno. contacto: 600 000 000
```

## Caso 3 · UV-9003
**Indicación (05/11/2026).** Mujer, nacida en 1961, nunca fumadora. Antecedente de TaLG resecado hace 2 años. En la cistoscopia flexible de control aparece una recidiva papilar única de 4 mm. Citología negativa.

**Decisión.** Fulguración en consulta el 26/11/2026. No hay anatomía patológica.

## Caso 4 · UV-9004
**Indicación (04/11/2026).** Hombre, nacido en 1960, exfumador. Hematuria. Cistoscopia: tres lesiones papilares, la mayor de 1,5 cm. Citología atípica.

**RTU (25/11/2026).** Resección convencional que el cirujano considera completa. Mitomicina en postoperatorio inmediato.

**Informe de AP**
```
Paciente: Luis Modelo Irreal   Historia clínica: 9900104
Hospital: Centro de Prueba
DIAGNÓSTICO: carcinoma urotelial papilar no invasivo de alto grado (pTa).
La muestra NO incluye muscular propia. No CIS. Sin invasión linfovascular.
Validado por: Dra. Ana Ejemplar, 30 de noviembre de 2026
```

## Caso 5 · UV-9005
**Indicación (06/11/2026).** Hombre, nacido en 1954, fumador. Hematuria. Cistoscopia: tumor papilar único de 2 cm y mucosa aterciopelada en el trígono. Citología positiva para alto grado.

**RTU (18/11/2026).** Resección completa con biopsias de las zonas eritematosas. Sin instilación inmediata (se sospecha alto riesgo).

**Informe de AP**
```
Paciente: Manuel Falso Inexistente   NHC 9900105   CIP: CLMA000000000000
DIAGNÓSTICO: (1) Tumor: carcinoma urotelial de alto grado, pT1. Detrusor presente sin infiltración.
(2) Biopsias trígono: carcinoma in situ.
Sin invasión linfovascular. Sin variantes.
```

## Caso 6 · UV-9006
**Indicación (09/11/2026).** Hombre, nacido en 1951, exfumador. Hallazgo en un TC. Cistoscopia: cinco lesiones papilares, la mayor de 3,5 cm. Citología negativa.

**RTU (27/11/2026).** Resección convencional completa. Mitomicina en postoperatorio inmediato.

**Informe de AP**
```
Nombre: Ramón Ficción Pruebas
Nº historia: 9900106
DIAGNÓSTICO: carcinoma urotelial papilar no invasivo de bajo grado (pTa), multifocal.
Presencia de detrusor. Ausencia de CIS. No ILV.
Dr. Jorge Ninguno
```

## Caso 7 · UV-9007
**Indicación (10/11/2026).** Mujer, nacida en 1963, fumadora. Síndrome miccional irritativo con citología positiva para alto grado. Cistoscopia: zonas eritematosas en la cúpula, sin lesión papilar.

**RTU (24/11/2026).** Biopsias frías y resección de las zonas eritematosas; el cirujano la considera completa. Sin instilación (no aplica).

**Informe de AP**
```
Paciente: Carmen Supuesta Ensayo  NHC: 9900107  Tel: 699 111 222
DIAGNÓSTICO: carcinoma urotelial in situ (pTis). No se identifica componente papilar ni invasor.
Muscular propia presente en una de las muestras.
```

## Caso 8 · UV-9008
**Indicación (11/11/2026).** Hombre, nacido en 1966, nunca fumador. Hematuria. Cistoscopia: lesión papilar única de 1 cm.

**RTU (01/12/2026).** Resección en bloque completa. Mitomicina en postoperatorio inmediato.

**Informe de AP**
```
Paciente: Sergio Inventado Demo   NHC: 9900108
DIAGNÓSTICO: carcinoma urotelial papilar de bajo grado con invasión focal de lámina propia (pT1).
Detrusor presente y libre. No CIS. Sin ILV.
```

## Caso 9 · UV-9009
**Indicación (12/11/2026).** Hombre, nacido en 1957, exfumador. Hematuria. Cistoscopia: lesión papilar única de 2,5 cm.

**RTU (26/11/2026).** Resección convencional completa. Mitomicina en postoperatorio inmediato.

**Informe de AP**
```
Paciente: Andrés Simulado Test   NHC: 9900109
DIAGNÓSTICO: carcinoma urotelial de alto grado, no invasivo (pTa), con un 20 % de componente micropapilar.
Muscular propia presente sin infiltración. No CIS. No se observa ILV.
```

## Caso 10 · UV-9010
**Indicación (13/11/2026).** Mujer, nacida en 1970, nunca fumadora. Cistoscopia por infecciones urinarias de repetición: lesión sobreelevada de 8 mm, de aspecto dudoso (papilar). Citología negativa.

**RTU (03/12/2026).** Resección convencional completa. Sin instilación (no aplica).

**Informe de AP**
```
Paciente: Elena Prueba Ficticia   NHC: 9900110   Fecha informe: 07/12/2026
DIAGNÓSTICO: cistitis folicular. Ausencia de neoplasia.
```

---

## Ejercicio extra · límites del desidentificador
Pasa este texto por `tools/desidentificador.html` y comprueba qué se escapa. **Respuesta:** el nombre, la profesión y la localidad escritos en texto libre no se detectan; solo los quita la revisión humana.
```
Se recibe muestra de José Martínez, de 71 años, agricultor de Villanueva de Prueba, remitido por el Dr. Gómez el 3/12/26.
DIAGNÓSTICO: carcinoma urotelial pT1 de alto grado, OMS 2004/2022, tumor de 3,5 cm.
```
