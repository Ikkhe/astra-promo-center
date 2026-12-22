
"use client";

import { useMemo, useState } from "react";
import * as XLSX from "xlsx";
import { categoryOf, type Sale } from "../monitoring";

type Row = Sale;

const demo: Row[] = [
  {
    chassis: "MH1-DEMO-001",
    dealer_code: "DLR001",
    promo_code: "PROMO-A",
    bast_date: "2026-12-01",
    claim_date: "2026-12-02",
    claim_result: "Submitted",
    promo_deadline: "2026-12-10",
  },
  {
    chassis: "MH1-DEMO-002",
    dealer_code: "DLR002",
    promo_code: "PROMO-A",
    bast_date: "2026-12-01",
    claim_date: null,
    claim_result: null,
    promo_deadline: "2026-12-10",
  },
  {
    chassis: "MH1-DEMO-003",
    dealer_code: "DLR001",
    promo_code: "PROMO-B",
    bast_date: "2026-11-01",
    claim_date: null,
    claim_result: null,
    promo_deadline: "2026-11-15",
  },
  {
    chassis: "MH1-DEMO-004",
    dealer_code: "DLR003",
    promo_code: "PROMO-A",
    bast_date: "2026-12-02",
    claim_date: "2026-12-05",
    claim_result: "Rejected",
    promo_deadline: "2026-12-10",
  },
];

export default function Dashboard() {
  const [rows, setRows] = useState<Row[]>(demo);
  const [filter, setFilter] = useState("Semua");
  const [query, setQuery] = useState("");
  const [note, setNote] = useState(
    "Mode demo: data contoh, bukan data produksi."
  );

  const categories = [
    "Claim H+1",
    "Belum Klaim",
    "Rejected",
    "Overdue",
    "Claim di luar H+1",
  ];

  const data = useMemo(
    () =>
      rows.map((row) => ({
        ...row,
        category: categoryOf(row),
      })),
    [rows]
  );

  const filtered = data.filter((row) => {
    const matchesCategory =
      filter === "Semua" ||
      (filter === "Perlu Verifikasi"
        ? !row.claim_result
        : row.category === filter);

    const searchText = [
      row.chassis,
      row.dealer_code,
      row.promo_code,
    ]
      .join(" ")
      .toLowerCase();

    return (
      matchesCategory &&
      searchText.includes(query.toLowerCase())
    );
  });

  function importFile(file: File) {
    const reader = new FileReader();

    reader.onload = (event) => {
      try {
        const workbook = XLSX.read(event.target?.result, {
          type: "array",
        });

        const sheet =
          workbook.Sheets[workbook.SheetNames[0]];

        const imported = XLSX.utils.sheet_to_json(
          sheet
        ) as Record<string, unknown>[];

        const parsed: Row[] = imported.map((item) => ({
          chassis: String(
            item.chassis ?? item.nomor_rangka ?? ""
          ),
          dealer_code: String(
            item.dealer_code ?? item.kode_dealer ?? ""
          ),
          promo_code: String(
            item.promo_code ?? item.kode_promo ?? ""
          ),
          bast_date: String(
            item.bast_date ?? item.tanggal_bast ?? ""
          ).slice(0, 10),

          claim_date:
            item.claim_date == null &&
            item.tanggal_klaim == null
              ? null
              : String(
                  item.claim_date ?? item.tanggal_klaim
                ),

          claim_result:
            item.claim_result == null &&
            item.hasil_klaim == null
              ? null
              : String(
                  item.claim_result ?? item.hasil_klaim
                ),

          promo_deadline: String(
            item.promo_deadline ??
              item.batas_klaim ??
              ""
          ).slice(0, 10),
        }));

        const invalid = parsed.some(
          (item) =>
            !item.chassis ||
            !item.dealer_code ||
            !item.promo_code ||
            !item.bast_date ||
            !item.promo_deadline
        );

        if (invalid) {
          throw new Error(
            "Kolom wajib belum lengkap. Periksa file Excel."
          );
        }

        setRows(parsed);
        setNote(
          `${parsed.length} baris berhasil dimuat ke tampilan demo.`
        );
      } catch (error) {
        const message =
          error instanceof Error
            ? error.message
            : "Terjadi kesalahan.";

        setNote("Impor gagal: " + message);
      }
    };

    reader.readAsArrayBuffer(file);
  }

  function exportFile() {
    const workbook = XLSX.utils.book_new();

    const worksheet = XLSX.utils.json_to_sheet(
      filtered
    );

    XLSX.utils.book_append_sheet(
      workbook,
      worksheet,
      "Monitoring"
    );

    XLSX.writeFile(
      workbook,
      "astra-promo-monitoring.xlsx"
    );
  }

  return (
    <main className="max-w-7xl mx-auto p-6">
      <header className="flex justify-between items-center">
        <b className="text-lg">
          <span className="text-red-600">ASTRA</span>{" "}
          PROMO CENTER
        </b>

        <span className="text-sm text-gray-500">
          Admin · Demo
        </span>
      </header>

      <section className="mt-8">
        <h1 className="text-2xl font-black">
          Dashboard Monitoring
        </h1>

        <p className="text-sm text-gray-500 mt-2">
          {note}
        </p>
      </section>

      <section className="flex flex-wrap gap-3 mt-5">
        <label className="btn border cursor-pointer">
          Impor Excel/CSV

          <input
            className="hidden"
            type="file"
            accept=".xlsx,.xls,.csv"
            onChange={(event) => {
              const file = event.target.files?.[0];

              if (file) {
                importFile(file);
              }

              event.target.value = "";
            }}
          />
        </label>

        <button
          className="btn red"
          onClick={exportFile}
        >
          Ekspor Excel
        </button>
      </section>

      <section className="grid sm:grid-cols-2 lg:grid-cols-5 gap-3 mt-5">
        {categories.map((category) => (
          <div
            className="panel p-4"
            key={category}
          >
            <p className="text-xs text-gray-500">
              {category}
            </p>

            <p className="text-3xl font-black mt-2">
              {
                data.filter(
                  (row) => row.category === category
                ).length
              }
            </p>
          </div>
        ))}
      </section>

      <section className="panel mt-6 overflow-hidden">
        <div className="p-4 flex flex-wrap gap-3 justify-between items-center">
          <b>Daftar Transaksi</b>

          <div className="flex flex-wrap gap-2">
            <input
              className="field max-w-52"
              placeholder="Cari transaksi"
              value={query}
              onChange={(event) =>
                setQuery(event.target.value)
              }
            />

            <select
              className="field max-w-48"
              value={filter}
              onChange={(event) =>
                setFilter(event.target.value)
              }
            >
              {[
                "Semua",
                ...categories,
                "Perlu Verifikasi",
              ].map((item) => (
                <option key={item} value={item}>
                  {item}
                </option>
              ))}
            </select>
          </div>
        </div>

        <div className="overflow-x-auto">
          <table>
            <thead>
              <tr>
                {[
                  "Nomor Rangka",
                  "Dealer",
                  "Promo",
                  "BAST",
                  "Klaim",
                  "Batas Klaim",
                  "Kategori",
                ].map((heading) => (
                  <th key={heading}>{heading}</th>
                ))}
              </tr>
            </thead>

            <tbody>
              {filtered.length > 0 ? (
                filtered.map((row) => (
                  <tr
                    key={
                      row.chassis + row.promo_code
                    }
                  >
                    <td>{row.chassis}</td>
                    <td>{row.dealer_code}</td>
                    <td>{row.promo_code}</td>
                    <td>{row.bast_date}</td>
                    <td>{row.claim_date ?? "—"}</td>
                    <td>{row.promo_deadline}</td>
                    <td>{row.category}</td>
                  </tr>
                ))
              ) : (
                <tr>
                  <td
                    colSpan={7}
                    className="text-center p-6 text-gray-500"
                  >
                    Tidak ada transaksi ditemukan.
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </section>

      <footer className="text-xs text-gray-400 mt-6">
        Astra Promo Center · Internal Monitoring System
      </footer>
    </main>
  );
}
