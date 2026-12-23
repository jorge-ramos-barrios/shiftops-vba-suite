# ShiftOps VBA Suite

Suite modular desarrollada en **Excel VBA** con motor gráfico **GDI+ en tema oscuro**, formularios construidos **100% por código** (sin controles incrustados en `.frx`), persistencia híbrida local/nube y panel de administración con auditoría integrada.

> **Nota de portafolio:** Repositorio completamente sanitizado y agnóstico a industria. No contiene libros productivos, datos internos, horarios ni estructura de personal. El archivo `examples/ShiftOps_Demo_Funcional.xlsx` expone únicamente la geometría técnica y el mapa de funciones del código. *(Arquitectura y lógica operativa de desarrollo propio, con apoyo de IA para depuración, refactorización y renderizado UI con GDI+).*

## Arquitectura Visual

```mermaid
flowchart LR
    UI["GDI+ Dark UI<br/>(10 UserForms 100% por código)"] --> CORE["Motor de Configuración<br/>(Ciclos A/B + Modo Extendido)"]
    CORE --> SAVE["Autosave Híbrido<br/>(Destino Principal + Respaldo Local)"]
    CORE --> CLEAN["Limpieza de Plantilla<br/>(Filas LOCKED + Seguro Previo)"]
    CORE --> XML["Persistencia<br/>(CustomXMLParts + Registro + WMI)"]
    UI --> AUDIT["Panel Admin 3 Pestañas<br/>(Ajustes · Perfiles · Auditoría)"]
```

### Vista previa de interfaz (Mockups vectoriales)

| Panel Compacto | Panel Admin (Modo Extendido) |
| :---: | :---: |
| ![Panel Compacto](docs/assets/panel_compacto.svg) | ![Panel Admin](docs/assets/panel_admin.svg) |

## Estructura del Repositorio

```text
shiftops-vba-suite/
├── src/
│   ├── modulos/        # Lógica modular, motor GDI+, Autosave, Limpieza, XML/Registro y WMI
│   ├── clases/         # Clases POO para botones interactivos, paleta de atajos y eventos
│   └── formularios/    # 10 UserForms (.frm) 100% por código + contenedores .frx limpios
├── examples/
│   └── ShiftOps_Demo_Funcional.xlsx   # Demo técnica de funciones y coordenadas (sin macros)
├── docs/
│   ├── INSTRUCTIVO.md                 # Guía paso a paso de importación y compilación
│   └── assets/                        # Mockups SVG de la interfaz oscura
├── .gitignore
└── README.md
```

## Capacidades Técnicas Destacadas

* **Formularios 100% dinámicos:** Todos los `UserForms` instancian sus controles (`MSForms.CommandButton`, `MSForms.TextBox`, `MSForms.Label`, `MSForms.Image`) mediante `Me.Controls.Add` en `UserForm_Initialize`. Los `.frx` son contenedores OLE vacíos válidos de 2,584 bytes sin controles `cmd` incrustados.
* **Condición extra unificada (`ModoExtendido`):** Un único indicador persistido en `CustomXMLParts` controla dinámicamente capacidades opcionales en guardado y limpieza (perfil adicional y plantilla alterna) sin acoplar reglas operativas.
* **Motor gráfico GDI+ (`EstilosUI.bas` y `clsBotonUI.cls`):** Renderizado con antialiasing, esquinas redondeadas, degradados, iconos vectoriales *duotone* y manejo de estados *hover* / foco por teclado.
* **Persistencia híbrida y auditoría (`Mantenimiento.bas` y `Autosave.bas`):** Resolución de rutas sincronizadas vía WMI (`StdRegProv`), verificación post-guardado, exportación PDF/TXT UTF-8, autenticación con *hash* con sal y respaldo automático del código VBA en `.zip`.
* **Productividad (`SpecialPaste.bas`, `Extra.bas`, `Limpieza.bas`):** Pegado inteligente de imágenes con anclaje configurable, corrector ortográfico con diccionario XML y reinicio de plantilla respetando filas marcadas como `LOCKED`.

## Inicio Rápido

Consulta la guía completa en [`docs/INSTRUCTIVO.md`](docs/INSTRUCTIVO.md). En resumen:
1. Abre `examples/ShiftOps_Demo_Funcional.xlsx` y guárdalo localmente como `.xlsm`.
2. Entra al editor VBA (`Alt + F11`) e importa los archivos de `src/modulos/`, `src/clases/` y `src/formularios/`.
3. Ejecuta **Depuración → Compilar VBAProject** para confirmar cero errores.
