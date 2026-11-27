import { writeFile } from "node:fs/promises";
import { createRequire } from "node:module";
import { join } from "node:path";
import { pathToFileURL } from "node:url";

const modules = process.env.TTB_ARTIFACT_MODULES;
const { Workbook, SpreadsheetFile } = modules
  ? await import(pathToFileURL(createRequire(join(modules, "resolver.cjs")).resolve("@oai/artifact-tool")))
  : await import("@oai/artifact-tool");

const root = new URL("../", import.meta.url);
const education = new URL("data/education/", root);
const navy = "#19324F";
const pale = "#E8EFF7";
const sum = (values) => values.reduce((a, b) => a + b, 0);
const add = (left, right) => left.map((value, index) => value + right[index]);

function splitCounts(total, weights) {
  const weightSum = sum(weights);
  const shares = weights.map((weight) => (total * weight) / weightSum);
  const assigned = shares.map(Math.floor);
  const remainder = shares.map((share, i) => ({ i, value: share - assigned[i] }))
    .sort((a, b) => b.value - a.value || a.i - b.i);
  for (const { i } of remainder.slice(0, total - sum(assigned))) assigned[i]++;
  return assigned;
}

function cell(sheet, address, value, format) {
  const range = sheet.getRange(address);
  range.values = [[value]];
  if (format) range.setNumberFormat(format);
}

function setHeader(range) {
  range.format.fill = navy;
  range.format.font = { name: "Aptos", bold: true, color: "#FFFFFF", size: 10 };
}

function apWorkbook() {
  const workbook = Workbook.create();
  const sheet = workbook.worksheets.add("Score Distributions by Grade");
  sheet.showGridLines = false;
  sheet.getRange("A1:AC42").format.font = { name: "Aptos", size: 10 };
  sheet.getRange("A1:V42").format.columnWidth = 5;
  sheet.getRange("W1:AC42").format.columnWidth = 12;
  sheet.getRange("A1:AC42").format.rowHeight = 18;
  sheet.getRange("C2:AB2").merge();
  cell(sheet, "C2", "SYNTHETIC AP-STYLE SCORE DISTRIBUTIONS BY STUDENT GROUP");
  setHeader(sheet.getRange("C2:AB2"));

  const groups = [
    ["9th Grade Students", 115480, [15.733, 20.218, 27.459, 21.522, 15.068]],
    ["10th Grade Students", 389725, [18.406, 23.291, 26.806, 18.893, 12.604]],
    ["11th Grade Students", 926315, [24.569, 24.132, 24.237, 17.164, 9.898]],
    ["12th Grade Students", 845673, [22.135, 24.602, 25.429, 17.075, 10.759]],
    ["Students no longer in High School", 9873, [17.191, 21.633, 25.267, 20.454, 15.455]],
    ["Students not yet in 9th Grade", 2965, [15.571, 20.783, 26.115, 21.768, 15.763]],
  ].map(([label, total, weights]) => ({ label, counts: splitCounts(total, weights) }));
  groups.push({
    label: "Total Scores - All Students",
    counts: groups.map((group) => group.counts).reduce(add),
  });
  const panels = [
    [5, "A", "R", [["A", "C"], ["D", "F"], ["G", "I"], ["J", "L"], ["M", "O"], ["P", "R"]]],
    [5, "W", "AC", [["W"], ["X"], ["Y"], ["Z"], ["AA"], ["AB", "AC"]]],
    [15, "A", "T", [["A", "D"], ["E", "G"], ["H", "J"], ["K", "M"], ["N", "P"], ["Q", "T"]]],
    [15, "W", "AC", [["W"], ["X"], ["Y"], ["Z"], ["AA"], ["AB", "AC"]]],
    [25, "A", "T", [["A", "D"], ["E", "G"], ["H", "J"], ["K", "M"], ["N", "P"], ["Q", "T"]]],
    [25, "W", "AC", [["W"], ["X"], ["Y"], ["Z"], ["AA"], ["AB", "AC"]]],
    [35, "B", "U", [["B", "E"], ["F", "H"], ["I", "K"], ["L", "N"], ["O", "Q"], ["R", "U"]]],
  ];

  panels.forEach(([start, first, last, columns], panel) => {
    const { label, counts } = groups[panel];
    const total = sum(counts);
    const roundedShares = counts.map((count) => Math.round((10000 * count) / total));
    const shareTotal = sum(roundedShares);
    const publishedThreePlus = sum(roundedShares.slice(0, 3));
    const mean = sum(counts.map((count, i) => count * (5 - i))) / total;
    const title = sheet.getRange(`${first}${start}:${last}${start}`);
    title.merge();
    cell(sheet, `${first}${start}`, label);
    setHeader(title);
    for (let r = start + 1; r <= start + 7; r++) {
      for (const [from, to] of columns) {
        if (to) sheet.getRange(`${from}${r}:${to}${r}`).merge();
      }
    }
    const [grade, , count, , share, summary] = columns.map(([left]) => left);
    cell(sheet, `${grade}${start + 1}`, "Score");
    cell(sheet, `${count}${start + 1}`, "No.");
    cell(sheet, `${share}${start + 1}`, "%");
    sheet.getRange(`${first}${start + 1}:${last}${start + 1}`).format.fill = pale;
    const setShare = (address, nominal, type) => {
      if (type === "text") cell(sheet, address, `${(nominal / 100).toFixed(2)}%`);
      else if (type === "fraction") cell(sheet, address, nominal / 10000, "0.00%");
      else cell(sheet, address, nominal / 100, "0.00");
    };
    counts.forEach((value, i) => {
      const row = start + 2 + i;
      cell(sheet, `${grade}${row}`, String(5 - i));
      cell(sheet, `${count}${row}`, value, "#,##0");
      setShare(`${share}${row}`, roundedShares[i], (panel + i) % 6 === 1 ? "text" : "points");
    });
    cell(sheet, `${grade}${start + 7}`, "Total");
    cell(sheet, `${count}${start + 7}`, total, "#,##0");
    setShare(`${share}${start + 7}`, shareTotal, panel % 3 === 0 ? "fraction" : "points");
    setShare(`${summary}${start + 4}`, publishedThreePlus, panel % 2 ? "fraction" : "text");
    cell(sheet, `${summary}${start + 7}`, `(Mean ${mean.toFixed(2)})`);
  });
  return workbook;
}

const subjects = [
  ["Mathematics", 31600], ["English Language", 30200], ["English Literature", 24600],
  ["Welsh Language", 23500], ["Welsh Literature", 5400], ["Combined Science", 23200],
  ["Biology", 8200], ["Chemistry", 7700], ["Physics", 7600], ["Geography", 11100],
  ["History", 10900], ["Religious Studies", 7200], ["Computer Science", 3600],
  ["Digital Technology", 4700], ["Business", 4100], ["Economics", 910],
  ["French", 3000], ["Spanish", 2700], ["German", 710], ["Latin", 135],
  ["Art and Design", 6300], ["Design and Technology", 4800], ["Food and Nutrition", 4100],
  ["Drama", 2300], ["Music", 1300], ["Media Studies", 1900],
  ["Physical Education", 5100], ["Psychology", 1600], ["Sociology", 2800],
  ["Statistics", 960],
];
const gradeWeights = [7, 13, 19, 23, 16, 11, 6, 3, 2];
const years = [2025, 2026];
const sexLabels = ["Female", "Male", "Male and Female"];
const ageLabels = ["All ages", "16"];

function gcseWorkbook() {
  const workbook = Workbook.create();
  const cover = workbook.worksheets.add("Cover sheet");
  cell(cover, "A1", "SYNTHETIC GCSE-STYLE GRADE PROFILE");
  cover.getRange("A1").format.font = { name: "Aptos", size: 15, bold: true, color: navy };
  cell(cover, "A3", "Independently generated examination entries for benchmark examples.");
  cell(cover, "A5", "Table 3 contains all records, including overlapping age and sex aggregates.");
  cell(cover, "A6", "Figures describe synthetic examination entries, not real students or published outcomes.");
  cover.getRange("A1:A6").format.columnWidth = 98;
  cover.showGridLines = false;

  const sheet = workbook.worksheets.add("Table 3");
  const aggregate = () => Object.fromEntries(ageLabels.map((age) => [
    age, sexLabels.map(() => Array(9).fill(0)),
  ]));
  const yearsOfSubjects = years.map((year, yearIndex) => {
    const totalSubject = aggregate();
    const values = subjects.map(([subject, entries], subjectIndex) => {
      const local = (subjectIndex * 37) % 29;
      const bySex = sexLabels.slice(0, 2).map((_, sexIndex) => {
        const ratio = (45 + ((subjectIndex * 19) % 11)) / 100;
        const expected = entries * (sexIndex === 0 ? ratio : 1 - ratio);
        const enrolled = Math.round(expected * (1 + yearIndex * ((local - 12) / 330)));
        const age16 = Math.floor(enrolled * (0.89 + (local % 9) / 100));
        const weights = gradeWeights.map((weight, grade) => {
          const shift = ((local + sexIndex * 11 + grade * 7) % 13 - 6 + yearIndex) / 48;
          return weight * (1 + shift);
        });
        const age16Grades = splitCounts(age16, weights);
        const otherAgeGrades = splitCounts(enrolled - age16,
          weights.map((weight, grade) => weight * (0.90 + 0.03 * grade)));
        return { age16Grades, allAgeGrades: add(age16Grades, otherAgeGrades) };
      });
      const counts = {
        "All ages": [bySex[0].allAgeGrades, bySex[1].allAgeGrades],
        16: [bySex[0].age16Grades, bySex[1].age16Grades],
      };
      for (const age of ageLabels) {
        counts[age].push(add(...counts[age]));
        counts[age].forEach((grades, i) => {
          totalSubject[age][i] = add(totalSubject[age][i], grades);
        });
      }
      return [subject, counts];
    });
    return [year, [["All subjects", totalSubject], ...values]];
  });
  const headers = ["Category", "Year", "Subject", "Location", "Age", "Sex", "Number sat",
    "A* %", "A*-A %", "A*-B %", "A*-C %", "A*-D %", "A*-E %", "A*-F %", "A*-G %", "A*-U %"];
  const records = yearsOfSubjects.flatMap(([year, profiles]) => profiles.flatMap(([subject, counts]) =>
    ageLabels.flatMap((age) => sexLabels.map((sex, i) => {
      const grades = counts[age][i];
      const total = sum(grades);
      let cumulative = 0;
      const shares = grades.map((count) => {
        cumulative += count;
        return Math.round((1e10 * cumulative) / total) / 1e8;
      });
      return ["GCSE", year, subject, "Wales", age, sex, total, ...shares];
    })),
  ));
  sheet.getRange(`A1:P${records.length + 1}`).values = [headers, ...records];
  sheet.getRange(`H2:O${records.length + 1}`).setNumberFormat("0.0");
  sheet.getRange("A1:P1").format.rowHeight = 24;
  sheet.getRange(`A1:P${records.length + 1}`).format.columnWidth = 14;
  sheet.getRange("C:C").format.columnWidth = 26;
  sheet.getRange("F:F").format.columnWidth = 22;
  setHeader(sheet.getRange("A1:P1"));
  sheet.freezePanes.freezeRows(1);
  sheet.showGridLines = false;
  return workbook;
}

async function save(workbook, cases, preview) {
  workbook.recalculate();
  if (process.env.TTB_ARTIFACT_PREVIEW_DIR) {
    const [sheetName, range, file] = preview;
    const png = await workbook.render({ sheetName, range, format: "png" });
    await writeFile(join(process.env.TTB_ARTIFACT_PREVIEW_DIR, file), new Uint8Array(await png.arrayBuffer()));
  }
  const xlsx = await SpreadsheetFile.exportXlsx(workbook);
  for (const caseName of cases) {
    await writeFile(new URL(`${caseName}/input.xlsx`, education), xlsx.data);
  }
}

await save(apWorkbook(), ["case_3_synthetic_ap_grade_groups"], ["Score Distributions by Grade", "A2:AC22", "ap-synthetic.png"]);
await save(gcseWorkbook(), ["case_1_synthetic_gcse_grade_pivot", "case_2_synthetic_gcse_sex_split"],
  ["Table 3", "A1:P12", "gcse-synthetic.png"]);
