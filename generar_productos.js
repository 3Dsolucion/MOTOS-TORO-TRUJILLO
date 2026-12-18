// generar_productos.js
// Uso: node generar_productos.js
// Requiere: npm install xlsx
// Lee "plantilla_productos.xlsx" y genera "productos.js"

const XLSX = require("xlsx");
const fs = require("fs");

const inputFile = "plantilla_productos.xlsx";
const outputFile = "productos.js";

function normalize(s) {
  return (s || "").toString().toUpperCase()
    .normalize("NFD").replace(/[\u0300-\u036f]/g, "");
}

function inferCompatibilidad(nombre, categoria) {
  const n = normalize(nombre);
  const compat = new Set();
  if (n.includes("TANK") && n.includes("TR180")) compat.add("TANK TR180");
  if (n.includes("POWER") && n.includes("TR180")) compat.add("POWER TR180");
  if (n.includes("FOX") && n.includes("TR180")) compat.add("FOX TR180");
  if (n.includes("JAGUAR") && n.includes("TR150")) compat.add("JAGUAR TR150");
  if (n.includes("LEON") && n.includes("TR200")) compat.add("LEON TR200");
  if (n.includes("REX") && n.includes("TR250")) compat.add("REX TR250");
  if (n.includes("REX") && n.includes("TR150")) compat.add("REX TR150");
  if (n.includes("R3X") && n.includes("TR250")) compat.add("R3X TR250");
  if (compat.size === 0) {
    const map = {
      tank: "TANK TR180", power: "POWER TR180", fox: "FOX TR180",
      jaguar: "JAGUAR TR150", leon: "LEON TR200", rex250: "REX TR250",
      rex150: "REX TR150", r3x: "R3X TR250"
    };
    if (map[categoria]) compat.add(map[categoria]);
  }
  return Array.from(compat);
}

function main() {
  if (!fs.existsSync(inputFile)) {
    console.error("❌ No se encontró " + inputFile);
    process.exit(1);
  }
  const wb = XLSX.readFile(inputFile);
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
  const productos = [];
  let idCounter = 1;
  rows.forEach(r => {
    const nombre = (r.nombre || "").toString().trim();
    if (!nombre) return;
    const categoria = (r.categoria || "").toString().trim().toLowerCase();
    const compatibleRaw = (r.compatible || "").toString().trim();
    let compatible = compatibleRaw
      ? compatibleRaw.split(",").map(x => x.trim()).filter(Boolean)
      : inferCompatibilidad(nombre, categoria);
    productos.push({
      id: idCounter++,
      name: nombre,
      price: Number(r.precio) || 0,
      image: (r.imagen || "").toString().trim(),
      category: categoria,
      description: (r.descripcion || "").toString().trim() || nombre,
      compatible
    });
  });
  const js = "// productos.js\n// Generado automáticamente. No editar a mano.\n// Total: " + productos.length + " productos\n\nconst PRODUCTOS = " + JSON.stringify(productos, null, 2) + ";\n\nwindow.PRODUCTOS = PRODUCTOS;\n";
  fs.writeFileSync(outputFile, js, "utf8");
  console.log("✅ " + outputFile + " generado con " + productos.length + " productos.");
}

main();