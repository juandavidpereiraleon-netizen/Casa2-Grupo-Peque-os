# Grupos pequeños Casa2

App instalable (PWA) para los grupos pequeños de Casa2 · Matrimonio Integral.
La app vive en la raíz de este repositorio y se publica con **GitHub Pages**; el servidor es `apps-script/Code.gs` (Google Apps Script).

> Este repositorio es público: `apps-script/Code.gs` va **sin** los IDs de los Sheets. La copia con los IDs está solo en el proyecto de Apps Script.

## Cómo ponerla a funcionar

Son dos partes:
- **`apps-script/Code.gs`**: el servidor. Va en Google Apps Script.
- **La raíz del repositorio** (`index.html`, `manifest.webmanifest`, `sw.js`, `img/`): la app que la gente instala en el celular. Se publica con GitHub Pages.

No toca el formulario de Liderazgo ni el calendario: solo los **lee**.

---

## 1. Crear el Apps Script (10 min)

1. Entra a **script.google.com** → **Nuevo proyecto**. Ponle de nombre *Grupos Casa2*.
2. Borra lo que trae y pega todo el contenido de `apps-script/Code.gs`.
3. Los IDs de los dos Sheets ya vienen puestos. (Si algún día cambian de Sheet, son estas líneas:)
   ```js
   const ID_LIDERES    = '...';
   const ID_CALENDARIO = '...';
   ```
   El ID es lo que está entre `/d/` y `/edit` en el link de cada Sheet:
   `https://docs.google.com/spreadsheets/d/`**`ESTE_ES_EL_ID`**`/edit`
4. Guarda. En el menú de funciones elige **`configurar`** → **Ejecutar** → acepta los permisos.
   En el Sheet de Liderazgo aparecen 5 pestañas nuevas: **Parejas, Grupos, Inscripciones, Fechas temporadas, Admins**.
5. En la pestaña **Admins** escribe el celular y nombre de tus papás y de quien tenga acceso de administrador.
6. **Implementar → Nueva implementación → ⚙ Aplicación web**
   - Ejecutar como: **Yo**
   - Quién tiene acceso: **Cualquier usuario**
   - Copia el link que termina en **`/exec`**.

## 2. Conectar la app

Abre `index.html` y busca esta línea (está cerca del inicio del `<script>`):
```js
const SCRIPT_URL = 'PEGA_AQUI_EL_LINK_EXEC_DEL_APPS_SCRIPT_DE_GRUPOS';
```
Pega ahí el link `/exec`. Mientras no lo pegues, la app abre en **modo demo**.

## 3. Publicar con GitHub Pages

**Settings → Pages → Build and deployment → Source: Deploy from a branch → Branch: `main` · carpeta `/ (root)` → Save.**
En un par de minutos queda en `https://juandavidpereiraleon-netizen.github.io/Casa2-Grupo-Peque-os/`.
Cada cambio que se suba a `main` se publica solo.
Para ver la demo con datos de ejemplo: agrega `?demo` al final del link.

---

## Cómo funciona

- **Entrar:** escriben el celular del esposo o de la esposa (sirve cualquiera de los dos).
  - Si ya está registrada → entra directo.
  - Si su celular está en la base de Liderazgo → entra sin registrarse, con su rol.
  - Si es nueva → nombre y celular del esposo y de la esposa, y autorizan el uso de datos.
- **Roles (columna Rol de la base de Liderazgo, se leen solos):**
  - `Jr`, `Sr`, `Kids`, `Tmt`, `School`, `Enlace`… → **líderes** de esa área: crean grupos.
  - `Coord Jr`, `Coord Kids`… → **coordinadores**: aprueban los grupos de su área (pestaña Coordinar).
  - `Directores` → aprueban grupos de cualquier área y publican los suyos sin aprobación.
  - Pestaña **Admins** → ven todo (pestaña Admin) y aprueban todo.
  - Si agregan un área nueva (ej. `Logística` y `Coord Logística`) funciona sin tocar el código.
    Una celda puede tener varios roles separados por coma: `Jr, Coord Kids`.
- **Aprobación:** el grupo de un líder queda *esperando aprobación* y las parejas no lo ven.
  El coordinador lo aprueba o lo devuelve con una nota; el líder lo corrige y lo reenvía.
  Si editan un grupo ya publicado, las parejas siguen viendo la versión aprobada hasta que
  la coordinación apruebe los cambios. La app tiene botones para avisarse por WhatsApp.
- **Fechas del grupo:** cada reunión con su fecha, hora de inicio y de fin (no un día fijo),
  dentro de las fechas de la temporada. La dirección exacta la ven todos, con botón de mapa.
- **ID:** cada pareja recibe un ID (`P-0001`) en la pestaña Parejas. Nadie lo ve.
- **Temporadas:** salen de la pestaña Temporadas del calendario. La app usa la temporada en curso;
  si estamos entre dos temporadas, usa la próxima. Al cambiar de temporada la app se ve limpia y
  lo anterior queda en el **Historial**.
- **Fechas de cada temporada** (las ponen los admins en la pestaña Admin de la app):
  *crear grupos desde*, *inscripciones desde* e *inscripciones y cambios hasta*.
  Antes de abrir inscripciones la gente ve los grupos pero no se puede inscribir. Después de la fecha
  límite nadie se inscribe ni se cambia solo; los líderes y admins sí pueden mover parejas.
  Si una fecha está vacía, esa parte queda abierta.
- **WhatsApp:** no hay link del chat en la app. El líder crea el chat y agrega a las parejas;
  en “Administrar grupo” tiene un botón para copiar los celulares de sus inscritos.
- **Cupo:** cuando se llena, nadie más se inscribe solo. El líder sí puede **agregar parejas a mano**
  (aunque esté lleno o cerrado) y **cerrar inscripciones** cuando quiera.
- **Una pareja, un grupo por temporada.** Si se inscriben en otro, salen del anterior.
- **Admins:** ven por temporada los totales, la ficha completa de cada grupo con sus inscritos
  (y un botón para copiar todo a Sheets), y la lista de **parejas sin grupo**
  con botón de WhatsApp y llamar. No usan contraseña: se reconocen por su celular en la pestaña Admins.
- **Cambio de número:** desde la entrada (“¿Cambiaron de número?”) buscan su nombre y ponen el nuevo.
  También se puede desde el perfil, y antes de inscribirse la app les pregunta si sus datos siguen iguales.
- **Fotos de los grupos:** quedan en la carpeta de Drive *Grupos Casa2 - Imágenes*.

## Reglas para no romper nada
- No cambies el orden de las columnas de Parejas, Grupos, Inscripciones, Fechas temporadas y Admins.
- No borres la columna *Token* de Parejas (si la borras, todos deben entrar de nuevo, nada más).
- No cambies la **Fecha inicio** de una temporada que ya tiene grupos: es su identificador.
- Si cambias `Code.gs`: **Implementar → Administrar implementaciones → ✏ → Versión: Nueva versión**.
  Así el link `/exec` sigue siendo el mismo.
- Si cambias la app: súbela a `main` y cambia `VERSION` en `sw.js`
  (por ejemplo `v5`) para que los celulares instalados se actualicen.
