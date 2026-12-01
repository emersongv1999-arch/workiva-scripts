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
  const iVersion = enc.indexOf("Version");
  if (iFecha < 0) return "No existe la columna Fecha";

  const hoy = new Date();
  const corte = new Date(hoy.getFullYear(), hoy.getMonth() - meses, hoy.getDate());
  const conservar = valores.filter(f => {
    if (f.every(c => c === "" || c === null)) return false;   // filas vacias fuera
    if (meses <= 0) return false;                             // 0 = borrar todo
    const d = leerFecha(f[iFecha], iVersion >= 0 ? f[iVersion] : "");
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

// Fecha de una fila. Desde la version 2026.12 el Auditor manda "aaaa-mm-dd HH:MM".
// Las versiones anteriores mandaban "dd-mm-aaaa HH:MM" y el Excel, en los dias
// 1 a 12, la convertia leyendo mes-dia: para esas se vuelven a cruzar dia y mes.
function leerFecha(v: string | number | boolean, version: string | number | boolean): Date | null {
  if (typeof v === "number") {
    const s = new Date(Math.round((v - 25569) * 86400000));
    const d = new Date(s.getUTCFullYear(), s.getUTCMonth(), s.getUTCDate(),
                       s.getUTCHours(), s.getUTCMinutes());
    const nueva = parseFloat(String(version)) >= 2026.12 - 1e-9;
    if (!nueva && d.getDate() <= 12) {
      return new Date(d.getFullYear(), d.getDate() - 1, d.getMonth() + 1,
                      d.getHours(), d.getMinutes());
    }
    return d;
  }
  const t = String(v).trim();
  let m = t.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2}))?/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0));
  m = t.match(/^(\d{2})-(\d{2})-(\d{4})(?:\s+(\d{2}):(\d{2}))?/);
  return m ? new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0)) : null;
}
