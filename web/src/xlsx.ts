import type { Feature, SheetData } from "write-excel-file/browser";

type Cell = { value: string | number | Date; type: StringConstructor | NumberConstructor | DateConstructor; format?: string } | null;
export type Column<T> = { header: string; width: number; cell: (row: T) => Cell };

export const text = (v: string | null | undefined): Cell => (v ? { value: v, type: String } : null);
export const num = (v: number | null | undefined): Cell => (v != null ? { value: v, type: Number } : null);
export const when = (iso: string): Cell => ({ value: new Date(iso), type: Date, format: "dd mmm yyyy hh:mm" });

/** Received, From and Email: the last three columns of every sheet. */
export const emailColumns = <T extends { received: string; from: string; subject: string }>(): Column<T>[] => [
  { header: "Received", width: 17, cell: (r) => when(r.received) },
  { header: "From", width: 30, cell: (r) => text(r.from) },
  { header: "Email", width: 60, cell: (r) => text(r.subject || "(no subject)") },
];

const colName = (n: number) => (n > 26 ? String.fromCharCode(64 + Math.floor((n - 1) / 26)) : "") + String.fromCharCode(65 + ((n - 1) % 26));

// Excel's filter/sort dropdowns on the header row (not built into write-excel-file).
function autoFilter(cols: number, lastRow: number): Feature<File | Blob | ArrayBuffer> {
  const ref = `A1:${colName(cols)}${lastRow}`;
  return {
    files: {
      transform: {
        "xl/worksheets/sheet{id}.xml": {
          transform: (xml) => (xml.includes("<autoFilter") ? xml : xml.replace("</sheetData>", `</sheetData><autoFilter ref="${ref}"/>`)),
        },
      },
    },
  };
}

/** Build and download a formatted .xlsx (frozen header, filters, numbers as numbers, dates as dates). */
export async function downloadXlsx<T>(rows: T[], columns: Column<T>[], sheet: string, fileName: string) {
  const { default: writeXlsxFile } = await import("write-excel-file/browser"); // loaded only when needed
  const data: SheetData = [
    columns.map((c) => ({ value: c.header, fontWeight: "bold" as const })),
    ...rows.map((r) => columns.map((c) => c.cell(r))),
  ];
  await writeXlsxFile(
    data,
    { sheet, stickyRowsCount: 1, columns: columns.map((c) => ({ width: c.width })) },
    { features: [autoFilter(columns.length, rows.length + 1)] },
  ).toFile(fileName);
}
