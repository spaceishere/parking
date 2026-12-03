import assert from "node:assert/strict";
import test from "node:test";
import XLSX from "xlsx";
import { attentionItems, formSummary, formTrend, mergeFormReports, parseFormReportFile, workedFloors } from "../app/form-report-model.ts";

const headers = [
  "ID",
  "Start time",
  "Completion time",
  "Email",
  "Name",
  "Last modified time",
  "ХАБЭА-ын заавар зааварчилгаатай танилцсан эсэх",
  "Таны нэр хэн бэ?",
  "Цэвэрлэгээ үйлчилгээ хийсэн цаг",
  "Та цэвэрлэж буй давхараа сонгоорой",
  "Цэвэрлэгээний нэр төрлүүд /Цэвэрлэсэн хэсгүүдээ сонгоно/",
  "Та нэмэлт давхар авч ажиллаж байна уу?",
  "Та хэдэн давхарт нэмэлтээр ажиллаж байна вэ?",
  "B1 зогсооолын цэвэрлэгээ хийсэн тэмдэглэл",
  "Аваарын шатны цэвэрлэгээ хийсэн тэмдэглэл",
  "Урсдаг шатны цэвэрлэгээ хийсэн тэмдэглэл",
  "Байршил Та хэдэн давхарт ажил гүйцэтгэж байна",
  "00 цаас бүрэн байгаа эсэх",
  "Гарын шингэн саван бүрэн байгаа эсэх",
  "Хогийн сав суллаж, уут сольсон эсэх",
  "00 өрөөний эвгүй үнэр болон агааржуулалт хэвийн эсэх",
  "00 өрөөнүүдийн толь хэвийн байгаа эсэх",
  "00 өрөөнүүдийн суултуурууд хэвийн байгаа эсэх",
  "00 өрөөний угаалтуур цорго хэвийн байгаа эсэх",
];

test("parses and summarizes a Forms control workbook", async () => {
  const rows = [
    headers,
    ["1", "8/7/26 09:00:00", "8/7/26 09:02:00", "", "", "", "Тийм", "Ажилтан А", "Үндсэн цэвэрлэгээ", "1-р давхар", "Шал угаах;Хог шүүрдэх;", "Тийм", "3-р давхар", "Тийм", "Үгүй", "Тийм", "2 давхар эр", "00 цаасны ороолт дүүрэн", "Дүүргэлттэй", "Тийм", "Бохир үнэргүй", "Тийм", "Тийм", "Тийм"],
    ["2", "8/7/26 10:00:00", "8/7/26 10:01:00", "", "", "", "Үгүй", "Ажилтан Б", "Хэсэгчилсэн цэвэрлэгээ", "2-р давхар", "Ариун цэврийн өрөөний цэвэрлэгээ;", "Үгүй", "", "", "", "", "2 давхар эм", "00 цаасны ороолт дууссан", "Дүүргэлтгүй", "Үгүй", "Бохир үнэртэй", "Үгүй", "Үгүй", "Үгүй"],
  ];
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(rows), "Sheet1");
  const bytes = XLSX.write(workbook, { type: "array", bookType: "xlsx" });
  const report = await parseFormReportFile(new File([bytes], "control.xlsx"));
  const summary = formSummary(report.records);

  assert.equal(report.records.length, 2);
  assert.equal(report.startDate, "2026-08-07");
  assert.equal(summary.uniqueWorkers, 2);
  assert.equal(summary.mainCleaning, 1);
  assert.equal(summary.partialCleaning, 1);
  assert.equal(summary.safetyNo, 1);
  assert.equal(summary.attentionRecords, 1);
  assert.deepEqual(workedFloors(report.records[0]), ["1-р давхар", "3-р давхар"]);
  assert.deepEqual(attentionItems(report.records[1]), [
    "ХАБЭА заавар",
    "00 цаас дууссан",
    "Саван дүүргэлтгүй",
    "Хогийн сав",
    "Эвгүй үнэр",
    "Толь",
    "Суултуур",
    "Угаалтуур, цорго",
  ]);
});

test("combines monthly uploads and shows every month across year boundaries", async () => {
  async function monthReport(name, dates) {
    const rows = dates.map((date, index) => [
      index + 1, date, "", "", "", "", "Тийм", "Ажилтан А", "Үндсэн цэвэрлэгээ",
      "1-р давхар", "Шал угаах;",
    ]);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([headers, ...rows]), "Sheet1");
    const bytes = XLSX.write(workbook, { type: "array", bookType: "xlsx" });
    return parseFormReportFile(new File([bytes], name));
  }

  const early = await monthReport("early.xlsx", ["9/3/26 9:00 AM", new Date(2026, 9, 2, 9)]);
  const late = await monthReport("late.xlsx", ["2026-12-04 09:00", "1/2/2027 09:00:00"]);
  const report = mergeFormReports([late, early, early]);
  assert.equal(report.records.length, 4);
  assert.deepEqual(formTrend(report.records, report.startDate, report.endDate, "all"), {
    monthly: true,
    data: [
      { name: "2026.09", value: 1 },
      { name: "2026.10", value: 1 },
      { name: "2026.11", value: 0 },
      { name: "2026.12", value: 1 },
      { name: "2027.01", value: 1 },
    ],
  });
});
