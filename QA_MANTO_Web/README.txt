QA MANTO - MÓDULO PROVEEDOR (CASE REGISTER 1A + COPA USAGE vs ACALOVEN)
=======================================================================

USO
---
1. Adjunte el archivo de plantilla (CASE REGISTER 1A + COPA USAGE).
2. Adjunte el archivo descargable (ACALOVEN).
3. Presione "Comparar y Actualizar" y revise el resumen en pantalla.
4. Descargue CASE_REGISTER_1A_ACTUALIZADO.xlsx.

REGLAS
------
- Identificador: Allocation Number.
- Action Code SYSDEL o DELVEN: se busca el Allocation Number en la plantilla y se elimina el registro.
- Proveedor que no existe en la plantilla y con Action Code distinto de SYSDEL/DELVEN: se agrega
  mapeando las columnas equivalentes (por nombre de encabezado).
- Proveedor que ya existe y no es SYSDEL/DELVEN: sin cambios (no aparece en el resumen).
- Rojo (eliminado) / verde (agregado) solo se ven en la web, no en el Excel.
- El Excel resultante conserva la estructura y el formato de la plantilla original.

EJECUTAR EN LOCAL
-----------------
npm install
npm start
