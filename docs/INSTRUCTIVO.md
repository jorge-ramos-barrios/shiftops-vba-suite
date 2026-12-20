# Instructivo de Instalación y Uso — ShiftOps VBA Suite

## 1. Requisitos previos
* Microsoft Excel para Windows (32 o 64 bits; todas las declaraciones de API usan `#If VBA7` / `PtrSafe`).
* Acceso al modelo de objetos de proyectos VBA habilitado únicamente si deseas usar `DiagnosticoAvanzado` o la exportación automática de módulos a `.zip`.

## 2. Preparar el libro de pruebas
1. Abre `examples/ShiftOps_Demo_Funcional.xlsx`.
2. Guárdalo en una carpeta local como **Libro de Excel habilitado para macros (`.xlsm`)**.
   * Este archivo `.xlsm` queda excluido automáticamente por `.gitignore` para evitar subir copias con datos locales al repositorio.
3. Revisa la pestaña **`Guia_Funciones`** para ver el mapa de módulos y atajos, y **`Plantilla`** para ajustar las rutas de prueba en `J15:J18` y los nombres de perfil en `W15:W18`.

## 3. Importar el código fuente (`src/`)
1. Presiona `Alt + F11` para abrir el Editor de Visual Basic (VBE).
2. En el Explorador de Proyectos, haz clic derecho sobre tu proyecto y selecciona **Importar archivo...**:
   * **Módulos estándar:** importa todos los `.bas` de `src/modulos/`.
   * **Clases:** importa `clsBotonUI.cls` y `clsItemAtajo.cls` desde `src/clases/`.
   * **Eventos de libro y hoja:** copia el contenido de `src/clases/ThisWorkbook.cls` dentro de `ThisWorkbook`, y el de `src/clases/Sheet2.cls` dentro del módulo de código de la hoja `Formato`.
   * **Formularios:** importa los 10 `.frm` de `src/formularios/` (sus archivos `.frx` acompañantes son contenedores OLE vacíos válidos de 2,584 bytes, sin controles incrustados; todos los controles se crean por código en `UserForm_Initialize`).

## 4. Compilación y verificación
1. En el editor VBA ve a **Depuración → Compilar VBAProject**.
2. Confirma que no aparezca ningún error de sintaxis ni referencia faltante.
3. Prueba abrir el panel principal ejecutando `Mantenimiento.AbrirMenuMantenimiento` (`Ctrl + Shift + P`) o la paleta de atajos con `Formatos.MostrarSelectorAtajos`.

## 5. Uso de la Condición Extra (`ModoExtendido`)
* Abre `frmPanelControl` → entra a **Modo Admin** → pestaña **2. PERFILES**.
* Activa o desactiva **`MODO EXTENDIDO: SÍ / NO`** y guarda los cambios.
* Este ajuste se almacena en `CustomXMLParts` (`<ModoExtendido>`) y controla dinámicamente:
  * La visualización del perfil extra en `frmSelectorDestino`.
  * La opción de **`PLANTILLA ALTERNA`** en `frmReinicioPlantilla`.

## 6. Seguridad de claves de demostración
* El paquete público incluye valores de demostración (`DEMO_ROUTES_KEY` y valores de *hash* de prueba).
* Si despliegas una copia local, cambia la contraseña de administrador desde el panel **2. PERFILES → CAMBIAR CONTRASEÑA** y define una clave de recuperación con `Mantenimiento.DefinirClaveRecuperacion`.
