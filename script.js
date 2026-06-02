// script.js — Dashboard Mal Pelayanan Publik 

      (function () {
        "use strict";

        const MONTH_ORDER = [
          "JANUARI",
          "FEBRUARI",
          "MARET",
          "APRIL",
          "MEI",
          "JUNI",
          "JULI",
          "AGUSTUS",
          "SEPTEMBER",
          "OKTOBER",
          "NOVEMBER",
          "DESEMBER",
        ];

        const MONTH_SHEETS = new Set(MONTH_ORDER);

        const MONTH_PRETTY = {
          JANUARI: "Januari",
          FEBRUARI: "Februari",
          MARET: "Maret",
          APRIL: "April",
          MEI: "Mei",
          JUNI: "Juni",
          JULI: "Juli",
          AGUSTUS: "Agustus",
          SEPTEMBER: "September",
          OKTOBER: "Oktober",
          NOVEMBER: "November",
          DESEMBER: "Desember",
        };

        const state = {
          /** @type {Array<Record<string, unknown>>} */
          allRows: [],
          usedSheets: [],
          /** @type {string | null} */
          selectedMonth: null,
          yearLabel: "2026",
        };

        function sortMonthNames(names) {
          const ix = new Map(MONTH_ORDER.map((m, i) => [m, i]));
          return [...names].sort(
            (a, b) =>
              (ix.get(normHeader(a)) ?? 99) - (ix.get(normHeader(b)) ?? 99),
          );
        }

        const CHART_PALETTE = [
          "#3b82f6",
          "#10b981",
          "#f59e0b",
          "#a855f7",
          "#06b6d4",
          "#ec4899",
          "#84cc16",
          "#f97316",
          "#6366f1",
          "#14b8a6",
          "#eab308",
          "#64748b",
        ];

        function normHeader(s) {
          return String(s ?? "")
            .trim()
            .replace(/\s+/g, " ")
            .toUpperCase();
        }

        function makeGetter() {
          const cache = new Map();
          return function pick(row, targetHeader) {
            const t = normHeader(targetHeader);
            if (!cache.has(t)) {
              const keys = Object.keys(row);
              const match = keys.find((k) => normHeader(k) === t);
              cache.set(t, match ?? null);
            }
            const key = cache.get(t);
            if (!key || row[key] === undefined || row[key] === null) return "";
            return row[key];
          };
        }

        function buildGetter(rows) {
          const g = makeGetter();
          if (rows.length) {
            Object.keys(rows[0]).forEach((k) => g(rows[0], k));
          }
          return g;
        }

        function normalizeLabel(v) {
          const s = String(v ?? "")
            .trim()
            .replace(/\s+/g, " ");
          return s || "";
        }

        function countBy(rows, getFn, headerName, options = {}) {
          const blankLabel = options.blankLabel ?? "(Kosong)";
          const map = new Map();
          for (const row of rows) {
            let v = normalizeLabel(getFn(row, headerName));
            if (!v) v = blankLabel;
            map.set(v, (map.get(v) || 0) + 1);
          }
          return [...map.entries()].sort((a, b) => b[1] - a[1]);
        }

        function isMonthlySheetName(name) {
          return MONTH_SHEETS.has(normHeader(name));
        }

        /** @param {*} v */
        function parseDateFlexible(v, getExcelSerialFallback) {
          if (v == null || v === "") return null;
          if (v instanceof Date && !Number.isNaN(+v)) return v;
          if (typeof v === "number") {
            if (!Number.isFinite(v)) return null;
            if (getExcelSerialFallback && v >= 25569 && v < 59000)
              return excelSerialToDate(v);
            if (Math.abs(v) < 4000) return null;
            const dNum = new Date(v);
            return Number.isNaN(+dNum) ? null : dNum;
          }
          const s = String(v).trim();
          if (!s) return null;
          const dStr = Date.parse(s);
          if (!Number.isNaN(dStr)) return new Date(dStr);
          if (/^\d{1,2}[./-]\d{1,2}[./-]\d{2,4}/.test(s)) {
            const p = parseIndoFlexible(s);
            if (p) return p;
          }
          return null;
        }

        /** Excel OA date serial → JS Date */
        function excelSerialToDate(serial) {
          const utc = (serial - 25569) * 86400000;
          return new Date(utc);
        }

        function parseIndoFlexible(s) {
          const cleaned = s.replace(/\s+/g, " ");
          let m = cleaned.match(
            /^(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4})(?:[, ]?\s*(.*))?$/,
          );
          if (m) {
            const [, d, mo, y, tail] = m;
            let h = 0,
              mn = 0,
              sec = 0;
            if (tail) {
              const t = tail.match(/(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?/);
              if (t) {
                h = +t[1];
                mn = +t[2];
                sec = t[3] != null ? +t[3] : 0;
              }
            }
            return new Date(+y, +mo - 1, +d, h, mn, sec);
          }
          return null;
        }

        /** Try derive hours from cell WAKTU PENYELESAIAN */
        function parseWaktuPenyelesaian(v) {
          if (v == null || v === "") return null;
          if (typeof v === "number") {
            if (!Number.isFinite(v)) return null;
            if (v >= 25569 && v < 60000) return null;
            if (v > 0 && v <= 366) return v * 24;
            if (v > 0 && v < 1) return v * 24;
            return null;
          }
          const s = String(v).trim();
          let m = s.match(/(\d+[.,]\d+|\d+)\s*(hari|day|hr|h)\b/i);
          if (m) return parseFloat(m[1].replace(",", ".")) * 24;
          m = s.match(/(\d+[.,]\d+|\d+)\s*(jam|hour|j)\b/i);
          if (m) return parseFloat(m[1].replace(",", "."));
          m = s.match(/(\d+)\s*:\s*(\d+)\s*:\s*(\d+)/);
          if (m) return +m[1] + +m[2] / 60 + +m[3] / 3600;
          m = s.match(/(\d+)\s*:\s*(\d+)/);
          if (m) return +m[1] + +m[2] / 60;
          return null;
        }

        /** @returns {{ hours:number } | null } */
        function durationHours(get, row) {
          const wp = parseWaktuPenyelesaian(get(row, "WAKTU PENYELESAIAN"));
          if (wp != null && Number.isFinite(wp) && wp > 0 && wp <= 8760)
            return { hours: wp, source: "kolom WAKTU PENYELESAIAN" };

          const asks = parseDateFlexible(get(row, "WAKTU BERTANYA"), true);
          let end =
            parseDateFlexible(get(row, "WAKTU DIJAWAB"), true) ||
            parseDateFlexible(get(row, "TANGGAL SELESAI"), true);

          const hasSelesai = /selesai/i.test(String(get(row, "STATUS")));
          const hasAnswer = normalizeLabel(get(row, "WAKTU DIJAWAB")) !== "";

          if (asks && end && end >= asks && (hasSelesai || hasAnswer)) {
            const h = (+end - +asks) / 3600000;
            if (h > 0 && h <= 8760)
              return {
                hours: h,
                source: "WAKTU BERTANYA → WAKTU DIJAWAB / TANGGAL SELESAI",
              };
          }
          return null;
        }

        /** Baris pengaduan: cukup jika salah satu kolom utama terisi ATAU ada konten bermakna di baris Excel. */
        function isProbablyDataRow(row, get) {
          const primary = [
            "STATUS",
            "KATEGORI",
            "SUMBER PESAN",
            "NAMA PENGIRIM",
            "LAYANAN",
            "UNIT BIDANG",
            "PERTANYAAN",
            "WAKTU BERTANYA",
            "WAKTU DIJAWAB",
            "PETUGAS",
            "EMAIL / USERNAME",
          ];
          if (primary.some((h) => normalizeLabel(get(row, h)))) return true;

          let nonEmptyCells = 0;
          let textLike = "";
          for (const k of Object.keys(row)) {
            if (k.startsWith("__")) continue;
            const v = normalizeLabel(row[k]);
            if (!v) continue;
            nonEmptyCells += 1;
            textLike += ` ${v}`;
          }
          if (nonEmptyCells === 0) return false;
          if (/selesai|pengadu|informasi|pengajuan|aduan/i.test(textLike))
            return true;
          return nonEmptyCells >= 2 || textLike.length >= 24;
        }

        function bucketWithOther(buckets, maxSeg) {
          if (buckets.length <= maxSeg) return buckets;
          const head = buckets.slice(0, maxSeg - 1);
          const rest = buckets.slice(maxSeg - 1);
          const sum = rest.reduce((a, b) => a + b[1], 0);
          return [...head, ["Lainnya", sum]];
        }

        function nonEmptyBuckets(buckets) {
          const t = buckets.reduce((acc, [, n]) => acc + n, 0);
          return t ? buckets : [["(Tanpa entri)", 1]];
        }

        function getFilteredRows() {
          if (!state.allRows.length) return [];
          if (!state.selectedMonth) return state.allRows;
          const m = normHeader(state.selectedMonth);
          return state.allRows.filter((r) => r.__sheet === m);
        }

        function refreshView() {
          const rows = getFilteredRows();
          renderDashboard(rows);
        }

        function updateSidebarMonths() {
          const setAvail = new Set(state.usedSheets.map((s) => normHeader(s)));
          document.querySelectorAll(".nav-month").forEach((btn) => {
            const mo = btn.getAttribute("data-month");
            const tag = btn.querySelector(".nav-tag");
            const hasData = mo && setAvail.has(normHeader(mo));
            btn.classList.toggle(
              "month-missing",
              state.usedSheets.length > 0 && !hasData,
            );
            if (state.usedSheets.length > 0 && !hasData)
              btn.setAttribute("disabled", "");
            else btn.removeAttribute("disabled");
            if (!tag) return;
            if (!state.usedSheets.length) {
              tag.textContent = "•";
              tag.className = "nav-tag text-[10px] text-slate-500";
              return;
            }
            if (
              hasData &&
              state.selectedMonth &&
              normHeader(mo) === normHeader(state.selectedMonth)
            ) {
              tag.textContent = "Data";
              tag.className =
                "nav-tag rounded bg-blue-600/70 px-1.5 py-0.5 text-[10px] font-semibold uppercase text-white";
            } else if (hasData) {
              tag.innerHTML =
                '<span class="inline-block h-2 w-2 shrink-0 rounded-full border border-slate-500 bg-transparent"></span>';
              tag.className =
                "nav-tag flex shrink-0 items-center justify-center text-slate-500";
            } else {
              tag.textContent = "—";
              tag.className =
                "nav-tag rounded bg-slate-700/70 px-1.5 py-0.5 text-[10px] font-medium uppercase text-slate-500";
            }
          });
          document.querySelectorAll(".nav-month").forEach((btn) => {
            const mo = btn.getAttribute("data-month");
            btn.classList.toggle(
              "nav-active",
              !!(
                mo &&
                state.selectedMonth &&
                normHeader(mo) === normHeader(state.selectedMonth)
              ),
            );
          });
        }

        function staffPreview(rows, get, maxShown) {
          const names = [];
          const seen = new Set();
          for (const row of rows) {
            const n = normalizeLabel(get(row, "PETUGAS"));
            if (n && !seen.has(n)) {
              seen.add(n);
              names.push(n);
            }
          }
          if (!names.length) return "";
          const m = typeof maxShown === "number" ? maxShown : 4;
          const head = names.slice(0, m);
          let s = head.join(", ");
          if (names.length > m) s += ` (+${names.length - m} lainnya)`;
          return s;
        }

        /** Baris judul (mis. REKAP PENGADUAN…) di atas header membuat baris 1 bukan header asli. */
        const CANONICAL_HEADER_MARKERS = [
          "NAMA PENGIRIM",
          "EMAIL / USERNAME",
          "WAKTU BERTANYA",
          "PERTANYAAN",
          "SUMBER PESAN",
          "JAWABAN",
          "KATEGORI",
          "STATUS",
          "PETUGAS",
          "LAYANAN",
          "UNIT BIDANG",
        ].map(normHeader);

        function detectHeaderRowIndex(sheet) {
          if (!sheet || !sheet["!ref"]) return 0;
          const full = XLSX.utils.decode_range(sheet["!ref"]);
          /** @type {unknown[][]} */
          const aoa = XLSX.utils.sheet_to_json(sheet, {
            header: 1,
            defval: "",
            blankrows: true,
          });
          let bestRi = -1;
          let bestScore = 0;
          const maxScan = Math.min(aoa.length, 30);
          for (let ri = 0; ri < maxScan; ri++) {
            const row = aoa[ri];
            if (!Array.isArray(row)) continue;
            let score = 0;
            for (const cell of row) {
              const h = normHeader(cell);
              if (!h) continue;
              if (CANONICAL_HEADER_MARKERS.includes(h)) score += 1;
            }
            if (score > bestScore) {
              bestScore = score;
              bestRi = ri;
            }
          }
          if (bestScore >= 2 && bestRi >= 0) return full.s.r + bestRi;

          const needNama = normHeader("NAMA PENGIRIM");
          for (let ri = 0; ri < maxScan; ri++) {
            const row = aoa[ri];
            if (!Array.isArray(row)) continue;
            if (row.some((c) => normHeader(c) === needNama))
              return full.s.r + ri;
          }
          return full.s.r;
        }

        /** Baris pertama rentang = header kolom; baris berikutnya = data. */
        function sheetToDataRows(sheet) {
          if (!sheet || !sheet["!ref"]) return [];
          const hdr = detectHeaderRowIndex(sheet);
          const full = XLSX.utils.decode_range(sheet["!ref"]);
          if (hdr > full.e.r)
            return XLSX.utils.sheet_to_json(sheet, {
              raw: true,
              defval: null,
              blankrows: false,
            });
          const rng = {
            s: { c: full.s.c, r: hdr },
            e: { c: full.e.c, r: full.e.r },
          };
          return XLSX.utils.sheet_to_json(sheet, {
            raw: true,
            defval: null,
            blankrows: false,
            range: rng,
          });
        }

        function mergeMonthlySheets(workbook) {
          /** @type {Array<Record<string, unknown>>} */
          const merged = [];

          const monthTabNames = workbook.SheetNames.filter((n) =>
            isMonthlySheetName(n),
          );
          if (!monthTabNames.length)
            return { rows: merged, usedSheets: [], hadMonthTabs: false };

          for (const name of monthTabNames) {
            const sheet = workbook.Sheets[name];
            if (!sheet) continue;
            const rows = sheetToDataRows(sheet);
            const get = buildGetter(rows);
            const sheetNorm = normHeader(name);
            for (const row of rows) {
              if (!isProbablyDataRow(row, get)) continue;
              merged.push({ ...row, __sheet: sheetNorm });
            }
          }

          const usedSet = new Set(merged.map((r) => r.__sheet));
          const usedSheets = sortMonthNames([...usedSet]);
          return { rows: merged, usedSheets, hadMonthTabs: true };
        }

        function summarize(rows) {
          const get =
            rows.length > 0
              ? (function () {
                  const getter = buildGetter(rows);
                  return (r, h) => getter(r, h);
                })()
              : () => "";

          let sumH = 0;
          let nDur = 0;
          /** @type {Map<string,string>} */
          const sourceNote = new Map();

          const staff = new Set();
          for (const row of rows) {
            const p = normalizeLabel(get(row, "PETUGAS"));
            if (p) staff.add(p);

            const d = durationHours(get, row);
            if (d) {
              sumH += d.hours;
              nDur += 1;
              sourceNote.set(d.source, d.source);
            }
          }

          const avgHours = nDur ? sumH / nDur : null;
          const avgNoteParts = [...sourceNote];
          const avgNote =
            avgNoteParts.length <= 2
              ? avgNoteParts.map(([x]) => x).join(" · ")
              : "Gabungan beberapa sumber waktu dalam data";

          let selesaiCount = 0;
          for (const row of rows) {
            if (/selesai/i.test(normalizeLabel(get(row, "STATUS"))))
              selesaiCount++;
          }
          const menungguCount = Math.max(0, rows.length - selesaiCount);
          const selesaiPct = rows.length
            ? (100 * selesaiCount) / rows.length
            : 0;

          return {
            total: rows.length,
            statusBuckets: countBy(rows, get, "STATUS"),
            avgHours,
            avgCount: nDur,
            avgNote,
            staffCount: staff.size,
            selesaiCount,
            menungguCount,
            selesaiPct,
            byKategori: countBy(rows, get, "KATEGORI"),
            bySumber: countBy(rows, get, "SUMBER PESAN"),
            byUnit: countBy(rows, get, "UNIT BIDANG"),
            byLayanan: countBy(rows, get, "LAYANAN").slice(0, 8),
            get,
          };
        }

        const chartsById = {};

        function destroyAllCharts() {
          Object.values(chartsById).forEach((ch) => {
            try {
              ch.destroy();
            } catch (_) {}
          });
          for (const k of Object.keys(chartsById)) delete chartsById[k];
        }

        function applyDarkChartDefaults() {
          if (typeof Chart === "undefined") return;
          Chart.defaults.color = "#1e293b";
          Chart.defaults.borderColor = "rgba(226, 232, 240, 0.5)";
        }

        function renderDonut(canvasId, bucketsRaw, maxSegments) {
          const el = document.getElementById(canvasId);
          if (!el || typeof Chart === "undefined") return;
          let buckets = bucketWithOther(bucketsRaw, maxSegments ?? 11);
          const totalRaw = buckets.reduce((a, b) => a + b[1], 0);
          if (!buckets.length || !totalRaw) buckets = [["(Belum ada data)", 1]];
          const labels = buckets.map(([k]) =>
            k.length > 36 ? `${k.slice(0, 33)}…` : k,
          );
          const values = buckets.map(([, v]) => v);
          const total = values.reduce((a, b) => a + b, 0);
          const isPlaceholder =
            buckets.length === 1 && buckets[0][0] === "(Belum ada data)";
          // create chart but disable built-in legend (we render external HTML legend)
          chartsById[canvasId] = new Chart(el, {
            type: "doughnut",
            data: {
              labels,
              datasets: [
                {
                  data: values,
                  backgroundColor: values.map((_, i) =>
                    isPlaceholder
                      ? "#cbd5e1"
                      : CHART_PALETTE[i % CHART_PALETTE.length],
                  ),
                  borderWidth: 0,
                  hoverOffset: 6,
                },
              ],
            },
            options: {
              responsive: true,
              maintainAspectRatio: false,
              cutout: "64%",
              plugins: {
                legend: { display: false },
                tooltip: {
                  callbacks: {
                    label(ctx) {
                      const n = Number(ctx.raw);
                      const pct = total ? ((n / total) * 100).toFixed(1) : "0";
                      return ` ${ctx.label}: ${n} (${pct}%)`;
                    },
                  },
                },
              },
            },
          });

          // generate external HTML legend if container exists
          try {
            const legendEl = document.getElementById("legend-" + canvasId);
            if (legendEl) {
              // clear existing
              legendEl.innerHTML = "";
              for (let i = 0; i < labels.length; i++) {
                const label = labels[i] || "(Kosong)";
                const val = values[i];
                const pct = total ? ((val / total) * 100).toFixed(1) : "0.0";
                const color = isPlaceholder
                  ? "#cbd5e1"
                  : CHART_PALETTE[i % CHART_PALETTE.length];

                const item = document.createElement("div");
                item.className = "legend-item";

                const sw = document.createElement("span");
                sw.className = "legend-swatch";
                sw.style.background = color;

                const txt = document.createElement("span");
                txt.style.wordBreak = "break-word";
                txt.textContent = `${label}: ${pct}%`;

                item.appendChild(sw);
                item.appendChild(txt);
                legendEl.appendChild(item);
              }
            }
          } catch (e) {
            // ignore legend generation errors
            console.warn("legend render failed", e);
          }
        }

        function renderBar(canvasId, title, buckets, hideValueLabels = false) {
          const el = document.getElementById(canvasId);
          if (!el || typeof Chart === "undefined") return;
          const labels = buckets.map(([k]) =>
            k.length > 48 ? `${k.slice(0, 45)}…` : k,
          );
          const values = buckets.map(([, v]) => v);
          const total = buckets.reduce((a, b) => a + b[1], 0);
          const isPh =
            buckets.length === 1 && buckets[0][0] === "(Tanpa entri)";
          chartsById[canvasId] = new Chart(el, {
            type: "bar",
            data: {
              labels,
              datasets: [
                {
                  label: title,
                  data: values,
                  backgroundColor: values.map((_, i) =>
                    isPh ? "#cbd5e1" : CHART_PALETTE[i % CHART_PALETTE.length],
                  ),
                  borderRadius: 6,
                  maxBarThickness: 26,
                  barPercentage: 0.85,
                  categoryPercentage: 0.8,
                },
              ],
            },
            options: {
              indexAxis: "y",
              responsive: true,
              maintainAspectRatio: false,
              plugins: {
                legend: { display: false },
                tooltip: {
                  callbacks: {
                    label(ctx) {
                      const n = Number(ctx.raw);
                      const pct = total ? ((n / total) * 100).toFixed(1) : "0";
                      return ` ${n} (${pct}%)`;
                    },
                  },
                },
              },
              scales: {
                x: {
                  ticks: { precision: 0, color: "#1e293b" },
                  grid: { color: "rgba(226, 232, 240, 0.5)" },
                  border: { color: "rgba(226, 232, 240, 0.5)" },
                },
                y: {
                  grid: { display: false },
                  border: { display: false },
                  ticks: {
                    color: "#1e293b",
                    font: { size: 11 },
                    autoSkip: false,
                  },
                },
              },
            },
            plugins: hideValueLabels
              ? []
              : [
                  {
                    id: "valueLabels",
                    afterDatasetsDraw(chart) {
                      const ctx = chart.ctx;
                      const dataset = chart.data.datasets[0];
                      const meta = chart.getDatasetMeta(0);
                      ctx.save();
                      ctx.fillStyle = "#1e293b";
                      ctx.font = "600 11px DM Sans, system-ui, sans-serif";
                      meta.data.forEach((bar, index) => {
                        const value = dataset.data[index];
                        const pct = total
                          ? ((value / total) * 100).toFixed(1)
                          : "0";
                        const label = `${pct}%`;
                        const textWidth = ctx.measureText(label).width;
                        const margin = 8;
                        let x = bar.x + bar.width - margin;
                        let align = "right";
                        if (bar.width < textWidth + margin * 2) {
                          x = bar.x + margin;
                          align = "left";
                        }
                        const y = bar.y + bar.height / 2;
                        ctx.textAlign = align;
                        ctx.textBaseline = "middle";
                        ctx.fillText(label, x, y);
                      });
                      ctx.restore();
                    },
                  },
                ],
          });

          try {
            const legendEl = document.getElementById("legend-" + canvasId);
            if (legendEl) {
              legendEl.innerHTML = "";
              const totalVal = values.reduce((a, b) => a + b, 0);
              for (let i = 0; i < labels.length; i++) {
                const label = labels[i] || "(Kosong)";
                const val = values[i];
                const pct = totalVal ? ((val / totalVal) * 100).toFixed(1) : "0.0";
                const color = isPh ? "#cbd5e1" : CHART_PALETTE[i % CHART_PALETTE.length];
                const item = document.createElement("div");
                item.className = "legend-item";
                const sw = document.createElement("span");
                sw.className = "legend-swatch";
                sw.style.background = color;
                const txt = document.createElement("span");
                txt.style.wordBreak = "break-word";
                txt.textContent = `${label}: ${pct}%`;
                item.appendChild(sw);
                item.appendChild(txt);
                legendEl.appendChild(item);
              }
            }
          } catch (e) {
            console.warn("bar legend render failed", e);
          }
        }

        function displayMonthPeriodLabel() {
          // Page title selalu "Mal Pelayanan Publik Cimahi"
          document.getElementById("page-title").textContent = "Mal Pelayanan Publik Cimahi";

          const key = state.selectedMonth
            ? normHeader(state.selectedMonth)
            : "";
          const nm = MONTH_PRETTY[key];
          const y = state.yearLabel || "2026";
          document.getElementById("hero-period").textContent = nm
            ? `${nm} ${y}`
            : `Rekap · ${y}`;
          document.getElementById("hero-line").textContent = nm
            ? `Rekapan ${nm} ${y}`
            : `Rekapan tahun ${y}`;
        }

        function renderDashboard(rows) {
          destroyAllCharts();
          applyDarkChartDefaults();

          document.getElementById("empty-state").classList.add("hidden");
          document.getElementById("dashboard").classList.remove("hidden");
          updateSidebarMonths();

          const s = summarize(rows);
          displayMonthPeriodLabel();

          document.getElementById("page-subtitle")?.remove();

          document.getElementById("kpi-total").textContent = String(s.total);
          document.getElementById("kpi-sub-total").textContent =
            state.selectedMonth && MONTH_PRETTY[normHeader(state.selectedMonth)]
              ? `${MONTH_PRETTY[normHeader(state.selectedMonth)]} ${state.yearLabel}`
              : "Gabungan sheet yang diimpor";

          document.getElementById("kpi-selesai").textContent = String(
            s.selesaiCount,
          );
          document.getElementById("kpi-sub-selesai").textContent =
            `${s.selesaiPct.toFixed(1)}% penyelesaian`;

          document.getElementById("kpi-menunggu").textContent = String(
            s.menungguCount,
          );

          const avgDays =
            s.avgHours != null ? (s.avgHours / 24).toFixed(1) : null;
          document.getElementById("kpi-avg").textContent =
            avgDays != null ? avgDays : "—";

          let noteText = "";
          if (avgDays != null && s.avgCount > 0) {
            noteText = `Berbasis ${s.avgCount} pengaduan.`;
            if (s.avgNote) noteText += ` ${s.avgNote}.`;
          } else noteText = "Belum ada data waktu yang cukup untuk rata-rata.";
          document.getElementById("kpi-avg-note").textContent = noteText;
          document.getElementById("kpi-sub-avg").textContent =
            avgDays != null ? "hari per pengaduan" : "";

          document.getElementById("kpi-staff").textContent = String(
            s.staffCount,
          );
          const prev = staffPreview(rows, s.get, 5);
          const subStaff = document.getElementById("kpi-sub-staff");
          subStaff.textContent = prev || "—";
          subStaff.title = prev;

          document.getElementById("hero-line").textContent =
            rows.length > 0
              ? `Tingkat penyelesaian ${s.selesaiPct.toFixed(1)}% · ${s.staffCount} petugas aktif`
              : "Belum ada baris pengaduan pada filter ini.";
          const heroBadge = document.getElementById("hero-badge");
          if (heroBadge) {
            heroBadge.classList.toggle("hidden", !rows.length);
          }

          renderDonut("chart-kategori", s.byKategori, 11);
          renderDonut("chart-sumber", s.bySumber, 11);
          renderBar("chart-layanan", "", nonEmptyBuckets(s.byLayanan), true);
        }

        function escapeHtml(s) {
          return String(s)
            .replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;");
        }

        function showError(message) {
          document.getElementById("empty-state").classList.remove("hidden");
          document.getElementById("dashboard").classList.add("hidden");
          const empty = document.getElementById("empty-state");
          empty.innerHTML = `
      <p class="text-base font-semibold text-red-400">Terjadi masalah memuat berkas</p>
      <p class="mx-auto mt-2 max-w-xl text-sm text-red-300/90">${escapeHtml(message)}</p>
      <p class="mt-4 text-sm text-slate-400">Pastikan berkas merupakan .xlsx rekap Anda dan ada sheet bernama salah satu dari: JANUARI … DESEMBER.</p>
    `;
          state.allRows = [];
          state.usedSheets = [];
          state.selectedMonth = null;
          updateSidebarMonths();
        }

        function resetEmptyCopy() {
          const empty = document.getElementById("empty-state");
          empty.innerHTML = `
      <p class="font-medium text-slate-200">Muat workbook rekap Anda</p>
      <p class="mx-auto mt-2 max-w-md text-sm text-slate-400">
        Unggah Excel dengan sheet bulan (JANUARI–DESEMBER). Rekap bisa difilter dari menu kiri.
      </p>
    `;
        }

        /** @type {HTMLElement | null} */
        let fileInputRef = document.getElementById("xlsx");
        /** @type {HTMLElement | null} */
        let fileHint = document.getElementById("file-hint");

        function processExcelData(data) {
          try {
            const wb = XLSX.read(data, {
              type: "array",
              cellDates: true,
              dense: false,
            });
            const { rows, usedSheets, hadMonthTabs } = mergeMonthlySheets(wb);
            if (!hadMonthTabs) {
              showError(
                "Tidak menemukan tab sheet bulan di workbook. Nama tab harus persis salah satu dari: JANUARI … DESEMBER (huruf apa pun, spasi tepi dihapus oleh sistem).",
              );
              return;
            }
            if (!rows.length) {
              showError(
                "Tab bulan ditemukan, tetapi tidak ada baris yang dikenali sebagai data pengaduan. Pastikan baris pertama masing-masing sheet adalah nama kolom (mis. NAMA PENGIRIM, PERTANYAAN, STATUS) dan ada isi pada baris data. Anda juga bisa pastikan kolom utama tidak kosong semua.",
              );
              return;
            }
            state.allRows = rows;
            state.usedSheets = usedSheets;
            state.selectedMonth = state.usedSheets[0];
            refreshView();
          } catch (err) {
            showError(err instanceof Error ? err.message : String(err));
          }
        }

        function saveToDB(buffer, name, size) {
          try {
            const req = indexedDB.open("RekapDB", 1);
            req.onupgradeneeded = (e) =>
              e.target.result.createObjectStore("files");
            req.onsuccess = (e) => {
              const db = e.target.result;
              const tx = db.transaction("files", "readwrite");
              tx.objectStore("files").put(
                { buffer, name, size },
                "latest-file",
              );
            };
          } catch (e) {
            console.warn("Gagal menyimpan ke IndexedDB", e);
          }
        }

        function loadFromDB() {
          try {
            const req = indexedDB.open("RekapDB", 1);
            req.onupgradeneeded = (e) =>
              e.target.result.createObjectStore("files");
            req.onsuccess = (e) => {
              const db = e.target.result;
              if (!db.objectStoreNames.contains("files")) return;
              const tx = db.transaction("files", "readonly");
              const getReq = tx.objectStore("files").get("latest-file");
              getReq.onsuccess = () => {
                const res = getReq.result;
                if (res && res.buffer) {
                  if (fileHint)
                    fileHint.textContent = `${res.name} (${(res.size / 1024).toFixed(0)} KB) (dipulihkan)`;
                  resetEmptyCopy();
                  processExcelData(res.buffer);
                }
              };
            };
          } catch (e) {
            console.warn("Gagal memuat dari IndexedDB", e);
          }
        }

        function onFileChosen(file) {
          if (!file) return;
          if (liveEventSource) {
            liveEventSource.close();
            liveEventSource = null;
          }
          if (fileHint)
            fileHint.textContent = `${file.name} (${(file.size / 1024).toFixed(0)} KB)`;
          resetEmptyCopy();

          const reader = new FileReader();
          reader.onload = (e) => {
            const data = /** @type {ArrayBuffer} */ (e.target?.result);
            if (data) {
              saveToDB(data, file.name, file.size);
              processExcelData(data);
            }
          };
          reader.onerror = () =>
            showError("Gagal membaca berkas dari perangkat Anda.");
          reader.readAsArrayBuffer(file);
        }

        if (fileInputRef) {
          fileInputRef.addEventListener("change", (ev) => {
            const files = /** @type {HTMLInputElement} */ (ev.target)?.files;
            if (files && files[0]) onFileChosen(files[0]);
          });
        }

        document.getElementById("month-nav")?.addEventListener("click", (e) => {
          const hit = /** @type {unknown} */ (e.target);
          if (!(hit instanceof Element)) return;
          const btn = hit.closest("button.nav-month");
          if (!btn || !(btn instanceof HTMLButtonElement) || btn.disabled)
            return;
          const mo = btn.getAttribute("data-month");
          if (!mo || !state.usedSheets.includes(normHeader(mo))) return;
          state.selectedMonth = normHeader(mo);
          refreshView();
        });

        let liveEventSource = null;

        async function loadFromLocalFile() {
          try {
            if (fileHint) fileHint.textContent = "Menyinkronkan Excel...";
            const response = await fetch("/testfile.xlsx?t=" + Date.now(), {
              cache: "no-store",
            });
            if (!response.ok) throw new Error("File Excel tidak ditemukan.");
            const buffer = await response.arrayBuffer();
            if (fileHint) fileHint.textContent = "LIVE: testfile.xlsx";
            resetEmptyCopy();
            processExcelData(buffer);
          } catch (err) {
            console.warn("Gagal live load:", err);
            loadFromDB();
          }
        }

        function setupLiveReload() {
          if (liveEventSource) return;
          liveEventSource = new EventSource("/live-reload");
          let debounceTimer;
          liveEventSource.onmessage = (e) => {
            if (e.data === "update") {
              clearTimeout(debounceTimer);
              debounceTimer = setTimeout(() => {
                loadFromLocalFile();
              }, 800);
            }
          };
          liveEventSource.onerror = () => {
            liveEventSource.close();
            liveEventSource = null;
            setTimeout(setupLiveReload, 5000);
          };
        }

        document.getElementById("btn-logout")?.addEventListener("click", () => {
          if (
            confirm("Keluar dari sesi ini dan hapus data rekap dari browser?")
          ) {
            sessionStorage.removeItem("isLoggedIn");
            try {
              const req = indexedDB.open("RekapDB", 1);
              req.onsuccess = (e) => {
                const db = e.target.result;
                if (db.objectStoreNames.contains("files")) {
                  const tx = db.transaction("files", "readwrite");
                  const clearReq = tx.objectStore("files").clear();
                  clearReq.onsuccess = () => location.reload();
                  clearReq.onerror = () => location.reload();
                } else {
                  location.reload();
                }
              };
              req.onerror = () => location.reload();
            } catch (e) {
              location.reload();
            }
          }
        });

        const loginScreen = document.getElementById("login-screen");
        const appContainer = document.getElementById("app-container");
        const loginForm = document.getElementById("login-form");
        const loginError = document.getElementById("login-error");

        function checkLogin() {
          if (sessionStorage.getItem("isLoggedIn") === "true") {
            loginScreen.classList.add("hidden");
            appContainer.classList.remove("hidden");
            appContainer.classList.add("flex");
            loadFromLocalFile();
            setupLiveReload();
          } else {
            loginScreen.classList.remove("hidden");
            appContainer.classList.add("hidden");
            appContainer.classList.remove("flex");
          }
        }

        if (loginForm) {
          loginForm.addEventListener("submit", (e) => {
            e.preventDefault();
            const user = document.getElementById("username").value;
            const pass = document.getElementById("password").value;
            if (user === "admin" && pass === "disdukcapil2026") {
              sessionStorage.setItem("isLoggedIn", "true");
              loginError.classList.add("hidden");
              checkLogin();
            } else {
              loginError.classList.remove("hidden");
            }
          });
        }

        checkLogin();
      })();
