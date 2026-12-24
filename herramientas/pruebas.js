// Pruebas de las funciones puras. Uso: node --test herramientas/pruebas.js
const test = require("node:test"), assert = require("node:assert/strict");
const F = require("../js/xl-formulas.js");
const tabla = (nombre, casos, fn) => casos.forEach((c) => test(nombre + " " + JSON.stringify(c[0]) + (typeof c[1] === "object" ? "" : " " + c[1]), () => assert.deepEqual(fn(...c.slice(0, -1)), c[c.length - 1])));

tabla("leerNumero", [["1.234,5", 1234.5], ["1,234.5", 1234.5], ["$ 1.200", 1200], ["(300)", -300], ["25%", 25], ["0.125", 0.125], ["1,5", 1.5], ["1.234.567", 1234567],
  ["1234.567", 1234.567], ["−7", -7], [".5", 0.5], ["12.05.2024", null], ["1.2.3", null], ["10-20", null], ["A1", null], ["", null], ["$", null], ["1.23.456,7", null],
  ["1.234", ".", 1.234], ["1.234", ",", 1234]], F.leerNumero);
tabla("comoTexto", [["001", "'001"], ["mar 1", "'mar 1"], ["=A1", "'=A1"], ["1-2", "'1-2"], ["TRUE", "'TRUE"], ["'cita", "''cita"], ["Fase 2", "Fase 2"], ["Total", "Total"],
  ["", ""], ["Marzo", "Marzo"]], F.comoTexto);
tabla("letra", [[1, "A"], [26, "Z"], [27, "AA"], [16384, "XFD"]], F.letra);
tabla("escalar", [["General", 1, false, "#,##0,"], ["#,##0.0", 2, true, '#,##0.0,," M"'], ['#,##0.0,," M"', 0, false, "#,##0.0"], ["$#,##0;($#,##0)", 1, false, "$#,##0,;($#,##0,)"],
  ["0.0%", 1, false, "0.0%"], ["dd-mm-yyyy", 1, false, "dd-mm-yyyy"], ['[Red]0.0;"a;b"0', 1, false, '[Red]0.0,;"a;b"0,'], ["General", 0, false, "General"]], F.escalar);
tabla("decimales", [["0", 1, "0.0"], ["0.0", -1, "0"], ["#,##0.00;(#,##0.00)", -1, "#,##0.0;(#,##0.0)"], ["0.0%", 1, "0.00%"], ["0.0E+00", 1, "0.00E+00"],
  ['0.0" x;y"', 1, '0.00" x;y"'], ["General", 1, "0.0"], ["dd-mm-yyyy", 1, "dd-mm-yyyy"]], F.decimales);
tabla("nivelEscala", [["#,##0.0,,", 2], ["#,##0", 0]], F.nivelEscala);
tabla("hardcodes", [["=A1*1.19", ["1.19"]], ["=ROUND(A1,2)", []], ["=A1*100+B2/12", ["100", "12"]], ["=VLOOKUP(A1,B:C,2,0)", []], ['="texto 25"&A1', []], ["='Hoja 2024'!A1", []],
  ["=IF(A1>5,ROUND(A1*3,2),0)", ["5", "3"]]], F.hardcodes);
tabla("tipo", [["=5*3", "dato"], ["=A1+B1", "formula"], ["='Hoja 1'!A1", "hoja"], ["=[Libro.xlsx]Hoja!A1", "archivo"], ['="hola!"&A1', "formula"], ["texto", ""], ["=ROUND(2.5,0)", "dato"]], F.tipo);
tabla("ciclarRefs", [["=A1+B$2", { f: "=$A$1+$B$2", modo: "$A$1" }], ["=$A$1", { f: "=A$1", modo: "A$1" }], ["=A$1", { f: "=$A1", modo: "$A1" }], ["=$A1", { f: "=A1", modo: "A1" }],
  ["=SUM(A:A)", { f: "=SUM($A:$A)", modo: "$A$1" }], ['=LOG10(A1)&"A1"', { f: '=LOG10($A$1)&"A1"', modo: "$A$1" }], ["=1+2", { f: "=1+2", modo: "" }],
  ["=$B3", "A$1", { f: "=B$3", modo: "A$1" }], ["=Hoja1!A1:B2", { f: "=Hoja1!$A$1:$B$2", modo: "$A$1" }]], F.ciclarRefs);
tabla("envuelta", [["=IFERROR(A1/B1,0)", "IFERROR", true], ["=IFERROR(A1,0)+IFERROR(B1,0)", "IFERROR", false], ['=IFERROR(A1,")")', "IFERROR", true], ["=SUM(A1)", "IFERROR", false]], F.envuelta);
tabla("volatil", [["=TODAY()", "TODAY"], ['=CELL("filename",A1)', ""], ["=SUM(A1)", ""], ['="NOW()"', ""]], F.volatil);
test("rompePatron", () => {
  const m = [["=R", "=X", "=R"], ["=R", 5, "=R"]];
  assert.equal(F.rompePatron(m, 0, 1), true); assert.equal(F.rompePatron(m, 0, 0), false); assert.equal(F.rompePatron(m, 1, 1), false);
});
test("direcciones", () => {
  assert.deepEqual(F.direcciones([[2, 2], [2, 3], [2, 4], [2, 6], [3, 1]]), ["B2:D2,F2,A3"]);
  assert.deepEqual(F.direcciones([[1, 1], [2, 1], [3, 1]]), ["A1:A3"]);
  assert.deepEqual(F.direcciones([]), []);
  const m = F.direcciones(Array.from({ length: 500 }, (_, i) => [(i + 1) * 1000, 700]), 240);
  assert.ok(m.every((d) => d.length <= 240)); assert.equal(m.join(",").split(",").length, 500);
});
