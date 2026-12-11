import { createRequire } from "node:module";
import { access } from "node:fs/promises";
import { join, resolve } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const [packages, input, output, selectedSheet] = process.argv.slice(2);
if (!packages || !input || !output) {
  throw new Error("Usage: node convert.mjs <Node packages> <input.xlsx> <output.xlsx> [sheet]");
}
if ([input, output].some(path => !path.toLowerCase().endsWith(".xlsx"))) {
  throw new Error("Input and output must use XLSX");
}
try {
  await access(output);
  throw new Error("Output already exists. Use a new output path.");
} catch (error) {
  if (error.code !== "ENOENT") throw error;
}
const require = createRequire(join(resolve(packages), "@oai", "artifact-tool", "package.json"));
const { FileBlob, SpreadsheetFile } = await import(pathToFileURL(require.resolve("@oai/artifact-tool")).href);
const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(input));
const templatePath = fileURLToPath(new URL("../assets/standard-bom.xlsx", import.meta.url));
const result = await SpreadsheetFile.importXlsx(await FileBlob.load(templatePath));

const columns = {
  model: ["商品型号", "规格型号、供应商编码/型号", "规格型号", "器件型号", "制造商料号", "厂家型号", "型号", "mpn", "manufacturer part number", "part number"],
  class: ["存货大类", "商品分类", "器件分类", "类别", "分类", "category"],
  name: ["存货名称", "名称", "器件名称", "物料名称", "part name", "name"],
  desc: ["说明", "描述", "商品描述", "description", "comment"],
  qty: ["购买数量", "quantity", "qty", "数量", "用量"],
  package: ["封装规格", "pcb footprint", "封装", "footprint", "package"],
  value: ["value", "阻值", "容值", "标称值"],
  manufacturer: ["品牌", "制造商", "manufacturer", "brand"],
  inventory: ["存货编码", "物料编码", "inventory id"],
  tolerance: ["容差", "精度", "tolerance"],
  voltage: ["电压", "额定电压", "voltage"],
  material: ["材质标准", "介质", "温度系数", "dielectric"],
  power: ["额定功率", "功率", "rated power"],
  ref: ["part reference", "designator", "reference", "器件位号", "位号"],
  country: ["国别", "country"],
  solder: ["焊接说明"],
  loss: ["子件损耗率"],
};
const categories = ["贴片电阻", "陶瓷电容", "钽电容", "电感", "磁珠", "无源晶振", "有源晶振", "晶体管", "IC集成芯片", "SMP系列连接器", "J30J系列连接器", "PCB板（裸板）-数控PCB裸板", "结构件", "风扇", "其他系列连接器", "变压器"];
const rank = new Map(categories.map((name, index) => [name, index]));
const normalizeHeader = value => String(value ?? "").trim().toLowerCase();
const present = value => value !== null && value !== undefined && String(value).trim() !== "";
const string = value => present(value) ? String(value).trim() : "";
const capture = (value, expression) => string(value).match(expression)?.[0] ?? null;
const verifiedDielectrics = new Map([
  ["HGC1210R7106K500NSVK", "X7R"], // https://item.szlcsc.com/8532823.html
  ["HGC1210R5226K250NSVK", "X5R"], // https://jlcpcb.com/partdetail/Chinocera-HGC1210R5226K250NSVK/C7472978
  ["FCC0805B105K500FT", "X7R"], // https://www.lcsc.com/product-detail/C5137478.html
  ["CC0805KRX7R9BB104", "X7R"], // https://www.lcsc.com/product-detail/C49678.html
]);
const profiles = new Map([
  ["BL8032GCB6TR", ["DCDC芯片", "同步降压转换器，输入 4.5–18V，输出电流 2A，SOT23-6"]],
  ["0452002.MRL", ["贴片保险丝", "一次性贴片保险丝，2A，125V AC/DC，2410"]],
  ["FHW0805UF6R8JST", ["电感", "贴片电感，6.8uH，±5%，0805"]],
  ["CN810L", ["微处理器复位芯片", "低功耗微处理器复位芯片，SOT-23-3"]],
  ["NCD0805G1", ["LED-0805", "片式发光二极管，0805"]],
  ["SMBJ15CA", ["双向TVS二极管", "双向 TVS，反向截止电压 15V，峰值脉冲电流 24.59A（10/1000us），SMB"]],
  ["SS210", ["肖特基二极管", "贴片肖特基整流二极管，100V，2A，SMA"]],
  ["ZET-CORE-201210ST6R8MBCA", ["电感", "一体成型电感，6.8uH，±20%，1.65A，0805"]],
]);

function readSheet(sheet) {
  const used = sheet.getUsedRange(true);
  if (!used) return null;
  const rows = used.values;
  for (const [index, row] of rows.slice(0, 30).entries()) {
    const labels = row.map(normalizeHeader);
    const mapping = Object.fromEntries(Object.entries(columns).map(([key, aliases]) => [
      key, aliases.map(alias => labels.indexOf(normalizeHeader(alias))).find(column => column >= 0) ?? -1,
    ]));
    const hasIdentity = [mapping.model, mapping.inventory, mapping.name, mapping.ref].some(column => column >= 0);
    if (!hasIdentity || Object.values(mapping).filter(column => column >= 0).length < 3) continue;
    const records = rows.slice(index + 1).flatMap(values => {
      const item = Object.fromEntries(Object.entries(mapping).map(([key, column]) => [key, values[column] ?? null]));
      const identified = [item.model, item.inventory, item.name, item.ref].some(present);
      const total = /^(?:[合总小]计|total|subtotal)$/i.test(string(item.name || item.model));
      return identified && !total ? [item] : [];
    });
    return { name: sheet.name, records };
  }
  return null;
}

function classify(item) {
  const given = string(item.class);
  if (rank.has(given)) return given;
  const text = [given, item.name, item.desc].filter(present).join(" ");
  if (/保险丝|熔断器|fuse/i.test(text)) return null;
  if (/贴片电阻|片式电阻|厚膜电阻|薄膜电阻|smd resistor|chip resistor/i.test(text)) return "贴片电阻";
  if (/陶瓷电容|贴片电容|MLCC|ceramic capacitor/i.test(text)) return "陶瓷电容";
  if (/钽电容|tantalum capacitor/i.test(text)) return "钽电容";
  if (/电感|inductor/i.test(text)) return "电感";
  if (/二极管|三极管|\bLED\b|TVS|MOS管|diode|transistor/i.test(text)) return "晶体管";
  if (/DC[- ]?DC|复位|集成芯片|ic chip|芯片/i.test(text)) return "IC集成芯片";
  return categories.find(category => text.includes(category)) ?? null;
}

function footprint(packageName, prefix) {
  const value = string(packageName);
  if (!value) return [null, null];
  const pattern = new RegExp("^(?:" + prefix + ")?([0-9]{4})$", "i");
  const size = value.match(pattern)?.[1];
  return size ? [prefix + size, size] : [value, null];
}

function parseQuantity(quantity) {
  const value = string(quantity).replace(/,/g, "");
  if (!value) return null;
  const number = Number(value);
  if (!Number.isFinite(number) || number < 0) throw new Error("Unrecognized quantity: " + quantity);
  return number;
}

function convert(item) {
  const category = classify(item);
  const model = string(item.model) || null;
  const profile = profiles.get(model);
  const specs = [item.name, item.desc].filter(present).join(" ");
  let name = profile?.[0] ?? (string(item.name) || category);
  let description = profile?.[1] ?? (string(item.desc || item.name).replace(/\s*编带$/, "") || null);
  let code = model;
  let packageName = string(item.package) || null;
  let value = item.value;
  const tolerance = item.tolerance ?? capture(specs, /±\s*\d+(?:\.\d+)?\s*%/);
  const toleranceText = typeof tolerance === "number" ? String(Math.round(tolerance * 10000) / 100) + "%" : string(tolerance).replace(/^±\s*/, "");
  const voltage = item.voltage ?? capture(specs, /\d+(?:\.\d+)?V(?:[~–]\d+(?:\.\d+)?V)?/i);
  let material = item.material;

  if (category === "贴片电阻") {
    name = category;
    const rawValue = value ?? capture(specs, /\d+(?:\.\d+)?[kKmM]?\s*Ω/);
    const resistance = string(rawValue).replace(/[\sΩ]/g, "").toUpperCase();
    value = /^\d+(?:\.\d+)?$/.test(resistance) ? Number(resistance) : resistance || null;
    const sourcePower = item.power ?? capture(specs, /\d+(?:\.\d+)?(?:mW|W)\b/);
    const power = new Map([["125mW", "1/8W"], ["100mW", "1/10W"]]).get(sourcePower) ?? sourcePower;
    const [prefixed, size] = footprint(packageName, "R");
    packageName = prefixed;
    code = present(value) && size ? value + "-" + packageName : null;
    description = ["RES SMD", value, toleranceText, power, size].filter(present).join(" ");
  } else if (category === "陶瓷电容" || category === "钽电容") {
    name = category;
    const ceramic = category === "陶瓷电容";
    const [prefixed, size] = footprint(packageName, ceramic ? "C" : "T");
    packageName = prefixed;
    value ??= capture(specs, /\d+(?:\.\d+)?[pnuµμ]F/);
    material ??= ceramic ? (capture(specs, /\b(?:X[567][RST]|C0G|NP0|Y5V)\b/i) ?? verifiedDielectrics.get(model)) : "TANT";
    material = string(material).toUpperCase() || null;
    if ([value, size, voltage, material].every(present)) {
      code = [value, ceramic ? packageName : size + "T", voltage, material].join("-");
    } else {
      code = null;
    }
    description = ["CAP", value, voltage, ceramic ? "CERAMIC" : "TANT", size, "SMD"].filter(present).join(" ");
  } else if (category === "电感") {
    value ??= capture(specs, /\d+(?:\.\d+)?[pnumµμ]H/);
    name = category;
  } else if (category === "IC集成芯片" && !profile) {
    if (/DC[- ]?DC/i.test(specs + " " + string(item.class))) name = "DCDC芯片";
    else if (/复位/.test(specs + " " + string(item.class))) name = "微处理器复位芯片";
  }

  return [
    null, item.inventory, category, name, value, packageName, description, tolerance, voltage,
    material ?? null, item.ref, parseQuantity(item.qty), item.manufacturer, item.country,
    model, item.solder, code, item.loss,
  ];
}

const sheets = selectedSheet ? [workbook.worksheets.getItem(selectedSheet)] : workbook.worksheets.items;
const candidates = sheets.map(readSheet).filter(candidate => candidate?.records.length);
candidates.sort((a, b) => b.records.length - a.records.length);
if (!candidates.length) throw new Error("No BOM records found. Check the worksheet and header names.");
if (candidates[1]?.records.length === candidates[0].records.length) {
  throw new Error("Multiple candidate worksheets contain the same number of records. Specify a worksheet.");
}
const source = candidates[0];
const rows = source.records.map(convert);
const categoryRank = category => rank.get(category) ?? categories.length;
rows.sort((a, b) => categoryRank(a[2]) - categoryRank(b[2]));
rows.forEach((row, index) => { row[0] = index + 1; });

const sheet = result.worksheets.getItem("BOM");
const base = sheet.getRange("A8:R8");
for (let row = 9; row < 8 + rows.length; row++) {
  sheet.getRange("A" + row + ":R" + row).copyFrom(base, "all");
}
const target = sheet.getRangeByIndexes(7, 0, rows.length, 18);
target.values = rows;
target.format.rowHeight = 13.8;
sheet.freezePanes.freezeRows(7);
result.recalculate();
const file = await SpreadsheetFile.exportXlsx(result);
await file.save(output);
const counts = {};
for (const row of rows) counts[row[2] ?? "未归类"] = (counts[row[2] ?? "未归类"] ?? 0) + 1;
console.log(JSON.stringify({
  sheet: source.name,
  items: rows.length,
  quantity: rows.reduce((sum, row) => sum + (row[11] ?? 0), 0),
  missingQuantity: rows.filter(row => row[11] === null).length,
  missingCode: rows.filter(row => row[16] === null).map(row => ({item: row[0], model: row[14]})),
  groups: counts,
}));

