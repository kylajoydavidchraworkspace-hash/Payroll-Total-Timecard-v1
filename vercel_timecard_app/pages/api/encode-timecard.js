import formidable from "formidable";
import ExcelJS from "exceljs";
export const config = { api: { bodyParser: false } };

const parseForm = (req) =>
  new Promise((res, rej) => {
    const form = formidable({ multiples: false });
    form.parse(req, (err, fields, files) => {
      if (err) rej(err);
      else res({ fields, files });
    });
  });

function excelToDate(v) {
  if (!v) return null;
  if (v instanceof Date) return v;
  if (typeof v === "number") return new Date(Math.round((v - 25569) * 86400 * 1000));
  if (typeof v === "string") return new Date(v);
  if (v.text) return new Date(v.text);
  return null;
}

function pickPunches(a) {
  const n = a.length;
  if (n >= 4) return [a[0], a[1], a[2], a[3]];
  if (n === 3) return [a[0], a[1], null, a[2]];
  if (n === 2) return [a[0], null, null, a[1]];
  if (n === 1) return [a[0], null, null, null];
  return [null, null, null, null];
}

function timeStr(d) {
  if (!d) return "";
  const hh = String(d.getHours()).padStart(2, "0");
  const mm = String(d.getMinutes()).padStart(2, "0");
  const ss = String(d.getSeconds()).padStart(2, "0");
  return `${hh}:${mm}:${ss}`;
}

export default async function handler(req, res) {
  if (req.method !== "POST") return res.status(405).end();

  try {
    const { files } = await parseForm(req);
    const txnFile = files.transaction;
    const tplFile = files.template;
    if (!txnFile || !tplFile) return res.status(400).send("Missing files");

    // load transaction
    const txnWb = new ExcelJS.Workbook();
    await txnWb.xlsx.readFile(txnFile.filepath);
    const txnSh = txnWb.worksheets[0];

    let headers = {};
    txnSh.getRow(1).eachCell((c, i) => (headers[String(c.value).toLowerCase()] = i));

    const empIdCol = headers["employee id"] || headers["id"] || headers["emp id"];
    const tsCol = headers["timestamp"];
    const dateCol = headers["date"];
    const timeCol = headers["time"];
    const empNameCol = headers["employee name"];

    const lookup = {};
    const nameMap = {};

    txnSh.eachRow((row, rn) => {
      if (rn === 1) return;
      const emp = row.getCell(empIdCol)?.value;
      if (!emp) return;
      const empId = String(emp).trim();

      let dt = null;
      if (tsCol) dt = excelToDate(row.getCell(tsCol).value);
      else {
        const d = excelToDate(row.getCell(dateCol).value);
        const t = excelToDate(row.getCell(timeCol).value);
        if (d && t) dt = new Date(d.getFullYear(), d.getMonth(), d.getDate(), t.getHours(), t.getMinutes(), t.getSeconds());
        else dt = d;
      }
      if (!dt) return;

      const key = empId + "|" + dt.toISOString().slice(0, 10);
      lookup[key] = lookup[key] || [];
      lookup[key].push(dt);

      if (empNameCol) {
        const nm = row.getCell(empNameCol).value;
        if (nm) nameMap[empId] = String(nm);
      }
    });

    Object.keys(lookup).forEach((k) => lookup[k].sort((a, b) => a - b));

    // load template
    const tplWb = new ExcelJS.Workbook();
    await tplWb.xlsx.readFile(tplFile.filepath);
    const tplSh = tplWb.worksheets[0];

    let tHead = {};
    tplSh.getRow(1).eachCell((c, i) => (tHead[String(c.value).toLowerCase()] = i));

    const cEmp = tHead["employee id"];
    const cFirst = tHead["first name"];
    const cDate = tHead["date"];
    const cWday = tHead["weekday"];
    const cIn = tHead["clock in"];
    const cLO = tHead["lunch out"];
    const cLI = tHead["lunch in"];
    const cOut = tHead["clock out"];

    tplSh.eachRow((row, rn) => {
      if (rn === 1) return;
      const emp = row.getCell(cEmp).value;
      const dt = excelToDate(row.getCell(cDate).value);
      if (!emp || !dt) return;
      const empId = String(emp).trim();
      const key = empId + "|" + dt.toISOString().slice(0, 10);
      const arr = lookup[key] || [];
      const [inn, lout, lin, outt] = pickPunches(arr);

      if (cFirst) {
        const full = nameMap[empId] || "";
        row.getCell(cFirst).value = full ? full.split(" ")[0] : "";
      }
      if (cWday) row.getCell(cWday).value = dt.toLocaleDateString("en-US", { weekday: "long" });

      if (cIn) row.getCell(cIn).value = timeStr(inn);
      if (cLO) row.getCell(cLO).value = timeStr(lout);
      if (cLI) row.getCell(cLI).value = timeStr(lin);
      if (cOut) row.getCell(cOut).value = timeStr(outt);
    });

    const buffer = await tplWb.xlsx.writeBuffer();
    res.setHeader("Content-Type","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    res.setHeader("Content-Disposition","attachment; filename=Total_Timecard_encoded.xlsx");
    res.send(Buffer.from(buffer));
  } catch (e) {
    console.error(e);
    res.status(500).send("Server Error");
  }
}

function readFileAsBuffer(path){
  const fs = require("fs");
  return fs.promises.readFile(path);
}
