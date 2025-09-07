import XLSX from "xlsx";
import fs from 'fs';
import path from "path";

const latexFileName = "coretosf11pt3_kosong.tex";
const latexFileNameFilled = "coretosf11pt3_filled.tex";
const excelFileName = "sf11.xlsx";

function getExcelData(xlsxPath, datas) {
  const wb = XLSX.readFile(xlsxPath);
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { defval: null });
  const firstRow = rows[0] || {};

  const mapData = [...Array.from({ length: 12 }).map((_, index) => 'v' + index), ...Array.from({ length: 11 }).map((_, index) => 'w' + `${index + 1}`)]
  let getFilter = mapData.filter(d => datas.includes(d));
  if (getFilter.length < 1) return [];
  const dataResult = datas.map(d => {
    return rows.map(s => s[d]);
  })
  return dataResult;
}

function getSoalLatex(latexContent) {
    const match = latexContent.match(/\{([^}]*)\}/);
    let arr = [];
    if (match) {
    arr = match[1]
        .split(",")
        .map(s => s.replace(/[{}\\_]/g, ""))
        .map(s => s.trim());
    }
    return arr;
}

function replaceJawabanLatex(latextContent, datas = []) {
    const mentahanLatexJawaban = "=e_=e_=$"; 
    const jawabanHasil = "=e_";
    const penutup = "=$";
    return latextContent.replace(mentahanLatexJawaban, `${datas.map(d => jawabanHasil + d).join('')}${penutup}`);
}

const transposeJoin = (grid) => {
  const cols = Math.max(...grid.map(r => r.length));
  return Array.from({ length: cols }, (_, c) =>
    grid.map(r => r[c]).filter(v => v !== undefined).join('')
  );
};

function getFindContent(arr) {
  const hasil = [];

  for (let i = 0; i < arr.length; i++) {
    for (let j = i + 1; j < arr.length; j++) {
      if (arr[i] === arr[j]) {
        let data1 = i+1
        if (data1 > 9) data1 = `{${data1}}`
        let data2 = j+1
        if (data2 > 9) data2 = `{${data2}}`
        hasil.push({
          indexes: [String(data1), String(data2)],
          dataIndexes: [arr[i], arr[j]]
        });
      }
    }
  }

  return hasil;
}

async function main() {
    const text = await fs.readFileSync(path.join(process.cwd(), latexFileName), "utf-8");
    const latexContents = text.toString().split("\n").filter(d => d);
    let textWrite = "";
    for (let raw of latexContents) {
        const latexSoalList = getSoalLatex(raw)
        const dataSelected = getExcelData(excelFileName, latexSoalList);
        const res = transposeJoin(dataSelected).slice(0, 11);
        let dataAwal = getFindContent(res);
        if (dataAwal.length < 1) {
            dataAwal = getFindContent(dataSelected);
        }
        textWrite += replaceJawabanLatex(raw, dataAwal?.[0]?.indexes || ['','']) + '\n';
    }
    fs.writeFileSync(latexFileNameFilled, textWrite);
    console.log(`Sudah terisi ke "${latexFileNameFilled}"`);
}

main();