# Publicación y operación del sitio de la Jornada UVP

Sigue los pasos en orden. La fuente única de datos es el Excel maestro **Puebla_JFSD_Ene27_completada.xlsx**.

## Qué hay en cada carpeta

| Ubicación | Para qué sirve | ¿Se sube a GitHub? |
|---|---|---|
| `sitio-jornada/index.html` | Sitio público | Sí |
| `sitio-jornada/admin.html` | Panel de coordinación (protegido con clave) | Sí |
| `sitio-jornada/catalog.json` | Cursos, fechas, aulas, cupos, formulario y preguntas (generado desde el Excel) | Sí |
| `sitio-jornada/assets/img/` | Logotipo, fotos institucionales y edificio Teocalli | Sí |
| `sitio-jornada/constancias/` | 5 plantillas oficiales (dic./ene. × curso/taller + certificado de IA agéntica) y el generador | Sí |
| `sitio-jornada/Code.gs` | Código de Apps Script (se pega en la hoja) | Sí (no contiene ligas ni claves) |
| `constancias-PRIVADO/enlaces_zoom.csv` | Ligas de Zoom de cada sesión virtual | **No** |
| `constancias-PRIVADO/codigos_constancias.csv` | Código de constancia de cada curso | **No** |
| `constancias-PRIVADO/REVISION_EXCEL.md` | Diferencias del Excel que coordinación debe confirmar | **No** |
| `herramientas/excel_a_catalogo.py` | Convierte el Excel en `catalog.json`, `Code.gs` y los CSV privados | No hace falta |

---

## Paso 1. Si cambias el Excel, regenera los datos

Desde la carpeta `1. La MICH`:

```powershell
python herramientas/excel_a_catalogo.py
```

Actualiza `catalog.json`, el bloque `OFFERINGS` de `Code.gs`, `enlaces_zoom.csv`, `codigos_constancias.csv` (conserva los códigos que ya existían) y `REVISION_EXCEL.md`. Revisa ese último archivo: lista títulos, horas o modalidades que no coinciden entre las pestañas Propuesta y Calendarización.

Reglas que aplica:
- Horario y duración: los de **Calendarización**. Título, facilitador, objetivo, temas y acreditación: los de **Propuesta**.
- Cupo: columna de cupos de su modalidad (presencial, virtual o plataforma), **un solo cupo por curso**, aunque tenga varias fechas (Power BI, Bioinformática, IA agéntica).
- «Requiere computadora»: cuando la fila *Liga de conexión* dice «Traer/Llevar equipo de cómputo».

## Paso 2. Apps Script (con la cuenta coord.formaciondocente@uvp.mx)

1. Abre la hoja de cálculo de la jornada → **Extensiones → Apps Script**.
2. Borra todo y pega el contenido de `sitio-jornada/Code.gs`. En `SITE_URL` escribe la dirección de GitHub Pages. Guarda.
3. Ejecuta **`authorizeServices`** y acepta los permisos. Se crean las pestañas `Inscripciones`, `Enlaces Zoom`, `Envíos Zoom`, `Códigos de constancia`, `Asistencia` y `Constancias`. Si ya existía una pestaña `Constancias` de la versión anterior, se renombra a «Constancias (versión anterior)» y se crea una nueva.
4. **Implementar → Administrar implementaciones → lápiz → Versión: Nueva versión → Implementar.** Acceso: **Cualquier usuario**. La URL `/exec` no cambia.
   - Cada cambio en `Code.gs` exige publicar una versión nueva; si no, sigue corriendo el código anterior.
   - Los correos salen de la cuenta que publica la implementación: debe ser `coord.formaciondocente@uvp.mx`.

## Paso 3. Cargar ligas de Zoom y códigos

1. Abre `constancias-PRIVADO/enlaces_zoom.csv` en Excel, copia todo **desde la fila 2** y pégalo como valores en la pestaña **Enlaces Zoom** desde A2.
2. Abre `constancias-PRIVADO/codigos_constancias.csv`, copia desde la fila 2 y pégalo en **Códigos de constancia** desde A2. (Si la pestaña tenía códigos de la versión anterior, bórralos primero: eran por sesión y ya no aplican.)
3. En la hoja: **Jornada UVP → Configurar clave del panel administrativo**.
4. Opcional: **Jornada UVP → Activar envío diario de enlaces de Zoom (7:00)**.

Desde ese momento el correo de confirmación incluye aula, piso y edificio (presencial) o el botón de Zoom (virtual), enlaces a Google Calendar y el archivo `jornada-uvp.ics` adjunto.

## Paso 4. Subir el sitio a GitHub

Dentro de `sitio-jornada`:

```powershell
git add -A
git commit -m "Actualización de la Jornada"
git push
```

Si es la primera vez, antes conecta el repositorio: `git remote add origin https://github.com/TU_USUARIO/jornada-uvp.git` y usa `git push -u origin main`. Después: **Settings → Pages → main / (root)**. Espera un par de minutos y recarga con Ctrl + F5.

## Paso 5. Probar desde el enlace publicado

1. Las cifras «En vivo» cargan (si dicen «—», revisa que publicaste la nueva versión del script).
2. Inscríbete con una cuenta de prueba a 3 cursos (uno virtual con liga). Revisa el correo: Zoom, aula, Google Calendar y el `.ics`. Comprueba que el cupo bajó en agenda y oferta.
3. **Mi agenda**: consulta con el mismo correo y matrícula, y prueba «Reenviar a mi correo».
4. Borra las filas de prueba de `Inscripciones`.

---

## Constancias: cómo funcionan

**Antes del 21 de diciembre** el sitio no muestra nada de constancias (`CERT_OPEN` en `Code.gs`). Después aparece la sección **Genera tu constancia** y el enlace en el menú.

1. **Al cierre de cada curso** se proyecta el QR del curso (panel → Códigos y QR → **QR**). El QR abre el sitio con el código escrito. Cada código solo funciona a partir de la hora de inicio de la última sesión de su curso (columna **Inicio**).
2. **Paso 1 – datos:** nombre completo (como se imprimirá), matrícula, curso (lista desplegable con toda la oferta; horas y fechas aparecen solas) y código del QR. El código debe ser del curso elegido.
3. **Paso 2 – encuesta obligatoria:** 4 reactivos con escala Totalmente de acuerdo / De acuerdo / Parcialmente de acuerdo / En desacuerdo, y comentario opcional.
4. **Paso 3 – descarga inmediata:** el PDF usa la plantilla según mes y duración, ajusta nombre y título largos, e imprime folio y QR de verificación.

| Plantilla | Cuándo |
|---|---|
| `diciembre-curso.pdf` / `enero-curso.pdf` | 2 h o de 4 a 12 h |
| `diciembre-taller.pdf` / `enero-taller.pdf` | exactamente 3 h |
| `certificado-ia-agentica.pdf` | «Introducción a la IA agéntica» (Certificado, 9 h) |

Controles de seguridad:
- **Una sola constancia por matrícula y curso.** Si alguien vuelve a intentarlo, recibe la misma constancia con el nombre original, sin poder cambiarlo.
- **Volver a descargar mi constancia:** con la matrícula (y el curso, opcional) recupera exactamente el PDF ya emitido, sin repetir la encuesta.
- **Asistencia real:** si pegas la lista de asistencia en la pestaña **Asistencia** (Curso ID | Matrícula | Nombre), solo esas matrículas pueden emitir para ese curso. Con `REQUIRE_ATTENDANCE_LIST = true` se exige lista para todos los cursos.
- La columna **Inscrito en la jornada** marca si la matrícula estaba inscrita en ese curso, para revisión.
- Coordinación puede **revocar**, **restablecer** o **corregir el nombre** desde el panel; todo queda en **Historial**.
- **Verificar un folio:** cualquiera escanea el QR del PDF o escribe el folio y ve si es auténtica.

## Panel de coordinación (`admin.html`)

Entra a `https://TU_USUARIO.github.io/jornada-uvp/admin.html` con la clave del Paso 3.

- **Cupos por curso:** inscritos, ocupación y disponibles; descarga en CSV.
- **Códigos y QR:** activar o desactivar, fechas de inicio y cierre, regenerar un código filtrado, imprimir el QR.
- **Constancias:** filtrar, revocar o restablecer, corregir nombres, CSV para Excel y **ZIP** con todas las constancias de un curso.
- **Encuesta de satisfacción:** resultados por curso y reactivo.

## Ajustes frecuentes

| Quiero… | Dónde |
|---|---|
| Cambiar cursos, horarios, aulas o cupos | El Excel → Paso 1 → pegar `Code.gs` y nueva versión → subir a GitHub |
| Cerrar inscripciones | `Code.gs`: `REGISTRATION_OPEN = false`, nueva versión |
| Abrir constancias antes para probar | `Code.gs`: `CERT_OPEN = ""` (y en el código de prueba deja vacío **Inicio**); vuelve a poner la fecha al terminar |
| Exigir lista de asistencia | `Code.gs`: `REQUIRE_ATTENDANCE_LIST = true` |
| Cambiar una liga de Zoom | Pestaña **Enlaces Zoom** (no hace falta tocar el sitio) |
| Cambiar fotos del encabezado | `assets/img/fotos/jornada-1..5.jpg` (1600 px de ancho, ~150 KB) |
| Cambiar los pisos del Teocalli | `catalog.json` → `teocalli` (o en `herramientas/excel_a_catalogo.py`) |
| Teléfono o correo de contacto | `index.html` (busca 266 94 88) y `CONTACT_*` en `Code.gs` |

## Privacidad

- Las ligas de Zoom no se publican en la página; solo viajan por correo a los inscritos.
- La URL de Apps Script solo escribe filas y devuelve cifras agregadas; el panel exige clave y solo responde a páginas en `github.io` o `localhost`.
- No publiques la hoja de cálculo: contiene nombres, correos y matrículas.
