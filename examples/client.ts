import { MiniExcel, writeXlsx, type Row } from "luovell-typescript";

const rows = [
  { title: "Rivers", copies: 5 },
  { title: "Roads", copies: 2 },
] satisfies Row[];
const book = await writeXlsx(rows, { sheetName: "Books" });
const titles: string[] = [];
for await (const title of MiniExcel.query(book, {
  hasHeaderRow: true,
  map: (row) => String(row.title),
}))
  titles.push(title);
console.log(titles.join(", "));
