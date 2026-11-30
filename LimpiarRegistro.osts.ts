// Office Script "LimpiarRegistro" para Registro_Auditor.xlsx (Excel en linea).
// Lo corre el flujo de limpieza de Power Automate (accion "Run script"),
// que recibe {"meses": N} del boton "Limpiar registros" del Monitoreo.
//   meses > 0 : deja solo las filas de los ultimos N meses
//   meses = 0 : borra todas las filas (deja la tabla y sus encabezados)
// Las filas cuya Fecha no se entiende se conservan. La tabla "Registro" y
// sus encabezados nunca se tocan, asi el flujo del registro sigue escribiendo.
function main(workbook: ExcelScript.Workbook, meses: number = 12): string {
  const tabla = workbook.getTable("Registro");
  if (!tabla) return "No existe la tabla Registro";
  const cuerpo = tabla.getRangeBetweenHeaderAndTotal();
  const valores = cuerpo.getValues();
  const n = valores.length;
  const enc = tabla.getHeaderRowRange().getValues()[0].map(v => String(v).trim());
  const iFecha = enc.indexOf("Fecha");
  if (iFecha < 0) return "No existe la columna Fecha";

  const hoy = new Date();
  const corte = new Date(hoy.getFullYear(), hoy.getMonth() - meses, hoy.getDate());
  const conservar = valores.filter(f => {
    if (f.every(c => c === "" || c === null)) return false;   // filas vacias fuera
    if (meses <= 0) return false;                             // 0 = borrar todo
    const d = leerFecha(f[iFecha]);
    return d === null || d >= corte;          // si la fecha no se entiende, se conserva
  });

  const k = conservar.length;
  if (k > 0) {
    cuerpo.getResizedRange(k - n, 0).setValues(conservar);    // reescribe arriba lo que queda
    if (n > k) tabla.deleteRowsAt(k, n - k);                  // borra el resto de una vez
  } else if (n > 0) {
    if (n > 1) tabla.deleteRowsAt(1, n - 1);
    tabla.getRangeBetweenHeaderAndTotal().clear(ExcelScript.ClearApplyTo.contents);
  }
  return `Quedan ${k} fila(s); se borraron ${n - k}.`;
}

function leerFecha(v: string | number | boolean): Date | null {
  if (typeof v === "number") return new Date(Math.round((v - 25569) * 86400000));
  const m = String(v).match(/^(\d{2})-(\d{2})-(\d{4})(?:\s+(\d{2}):(\d{2}))?/);
  return m ? new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0)) : null;
}
