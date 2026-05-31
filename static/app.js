const state = {
  result: null,
  category: "all",
  status: "all",
  search: "",
};

const els = {
  leftFile: document.getElementById("leftFile"),
  rightFile: document.getElementById("rightFile"),
  wireScale: document.getElementById("wireScale"),
  compareBtn: document.getElementById("compareBtn"),
  resetBtn: document.getElementById("resetBtn"),
  exportBtn: document.getElementById("exportBtn"),
  statusLine: document.getElementById("statusLine"),
  resultBody: document.getElementById("resultBody"),
  categoryTabs: document.getElementById("categoryTabs"),
  statusFilter: document.getElementById("statusFilter"),
  searchInput: document.getElementById("searchInput"),
  diffItems: document.getElementById("diffItems"),
  totalItems: document.getElementById("totalItems"),
  wireMetric: document.getElementById("wireMetric"),
  terminalMetric: document.getElementById("terminalMetric"),
  connectorMetric: document.getElementById("connectorMetric"),
};

const numberFormatter = new Intl.NumberFormat("zh-CN", {
  maximumFractionDigits: 6,
});

function escapeHtml(value) {
  return String(value ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

function formatNumber(value) {
  return numberFormatter.format(Number(value || 0));
}

function setBusy(isBusy) {
  els.compareBtn.disabled = isBusy;
  els.resetBtn.disabled = isBusy;
  els.exportBtn.disabled = isBusy;
  els.compareBtn.textContent = isBusy ? "对比中" : "开始对比";
}

function setStatus(message, isError = false) {
  els.statusLine.textContent = message;
  els.statusLine.style.color = isError ? "#b42318" : "";
}

async function runCompare() {
  setBusy(true);
  setStatus("正在解析两个工作簿并汇总物料用量。");

  try {
    const hasUpload = els.leftFile.files.length > 0 || els.rightFile.files.length > 0;
    let response;
    if (hasUpload) {
      const form = new FormData();
      if (els.leftFile.files[0]) form.append("leftFile", els.leftFile.files[0]);
      if (els.rightFile.files[0]) form.append("rightFile", els.rightFile.files[0]);
      form.append("wireScale", els.wireScale.checked ? "true" : "false");
      response = await fetch("/api/compare", { method: "POST", body: form });
    } else {
      response = await fetch(`/api/compare?wireScale=${els.wireScale.checked ? "true" : "false"}`);
    }

    const data = await response.json();
    if (!response.ok || data.error) {
      throw new Error(data.error || "对比失败");
    }

    state.result = data;
    render();
  } catch (error) {
    state.result = null;
    clearSummary();
    els.resultBody.innerHTML = `<tr><td colspan="8" class="empty">${escapeHtml(error.message)}</td></tr>`;
    setStatus(error.message, true);
  } finally {
    setBusy(false);
  }
}

function clearSummary() {
  els.diffItems.textContent = "-";
  els.totalItems.textContent = "-";
  els.wireMetric.textContent = "-";
  els.terminalMetric.textContent = "-";
  els.connectorMetric.textContent = "-";
}

function render() {
  if (!state.result) return;
  const { summary } = state.result;
  els.diffItems.textContent = formatNumber(summary.diffItems);
  els.totalItems.textContent = formatNumber(summary.totalItems);
  els.wireMetric.textContent = metricText(summary.byCategory.wire);
  els.terminalMetric.textContent = metricText(summary.byCategory.terminal);
  els.connectorMetric.textContent = metricText(summary.byCategory.connector);

  const rows = getFilteredRows();
  renderTable(rows);
  setStatus(
    `已完成：${summary.totalItems} 项纳入对比，${summary.diffItems} 项存在差异；BOM核对源行 ${summary.leftSourceRows}，XP BOM源行 ${summary.rightSourceRows}。`,
  );
}

function metricText(metric) {
  return `${formatNumber(metric.diffItems)} / ${formatNumber(metric.items)}`;
}

function getFilteredRows() {
  if (!state.result) return [];
  const keyword = state.search.trim().toLowerCase();
  return state.result.rows.filter((row) => {
    const categoryPass = state.category === "all" || row.category === state.category;
    const statusPass =
      state.status === "all" ||
      (state.status === "diff" ? row.status !== "一致" : row.status === state.status);
    const haystack = [
      row.categoryLabel,
      row.key,
      row.status,
      row.leftDetail,
      row.rightDetail,
      ...(row.aliases || []),
    ]
      .join(" ")
      .toLowerCase();
    const searchPass = !keyword || haystack.includes(keyword);
    return categoryPass && statusPass && searchPass;
  });
}

function renderTable(rows) {
  if (!rows.length) {
    els.resultBody.innerHTML = '<tr><td colspan="8" class="empty">没有符合当前筛选条件的物料</td></tr>';
    return;
  }

  els.resultBody.innerHTML = rows
    .map((row) => {
      const statusClass = row.status === "一致" ? "status-ok" : "status-diff";
      return `
        <tr>
          <td><span class="badge badge-${row.category}">${escapeHtml(row.categoryLabel)}</span></td>
          <td class="key">${escapeHtml(row.key)}</td>
          <td class="num">${formatNumber(row.leftQty)}</td>
          <td class="num">${formatNumber(row.rightQty)}</td>
          <td class="num ${statusClass}">${formatNumber(row.diff)}</td>
          <td>${escapeHtml(row.unit)}</td>
          <td class="${statusClass}">${escapeHtml(row.status)}</td>
          <td class="detail">
            <div><strong>BOM</strong>：${escapeHtml(row.leftDetail || "-")}</div>
            <div><strong>XP</strong>：${escapeHtml(row.rightDetail || "-")}</div>
          </td>
        </tr>
      `;
    })
    .join("");
}

function updateFileLabel(input) {
  const label = input.closest(".file-picker").querySelector("span");
  label.textContent = input.files[0] ? input.files[0].name : "选择替换文件";
}

async function exportCsv() {
  const rows = getFilteredRows();
  if (!rows.length) {
    setStatus("当前筛选条件下没有可导出的数据。", true);
    return;
  }
  const csvContent = buildCsvContent(rows);
  const blob = new Blob([csvContent], { type: "text/csv;charset=utf-8" });
  const fileName = `bom_material_compare_${new Date().toISOString().slice(0, 10)}.csv`;

  els.exportBtn.disabled = true;
  setStatus("请选择CSV保存位置。");
  try {
    const saveMode = await saveCsvBlob(blob, fileName, rows);
    if (saveMode === "cancelled") {
      setStatus("已取消CSV导出。");
      return;
    }
    const suffix = saveMode === "download" ? "，当前浏览器已使用默认下载方式" : "";
    setStatus(`已导出 ${rows.length} 行CSV${suffix}。`);
  } catch (error) {
    setStatus(`CSV导出失败：${error.message}`, true);
  } finally {
    els.exportBtn.disabled = false;
  }
}

function buildCsvContent(rows) {
  const header = ["类别", "对比键", "BOM核对用量", "XP BOM用量", "差异", "单位", "状态", "BOM明细", "XP明细"];
  const body = rows.map((row) => [
    row.categoryLabel,
    row.key,
    row.leftQty,
    row.rightQty,
    row.diff,
    row.unit,
    row.status,
    row.leftDetail,
    row.rightDetail,
  ]);
  return `\uFEFF${[header, ...body].map(toCsvRow).join("\r\n")}`;
}

async function saveCsvBlob(blob, fileName, rows) {
  const localSaveMode = await saveCsvWithLocalDialog(rows, fileName);
  if (localSaveMode) return localSaveMode;

  if ("showSaveFilePicker" in window) {
    try {
      const handle = await window.showSaveFilePicker({
        suggestedName: fileName,
        types: [
          {
            description: "CSV文件",
            accept: { "text/csv": [".csv"] },
          },
        ],
      });
      const writable = await handle.createWritable();
      await writable.write(blob);
      await writable.close();
      return "picker";
    } catch (error) {
      if (error.name === "AbortError") return "cancelled";
    }
  }

  downloadCsv(blob, fileName);
  return "download";
}

async function saveCsvWithLocalDialog(rows, fileName) {
  try {
    const response = await fetch("/api/save-csv", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ fileName, rows }),
    });
    if (!response.ok) return "";
    const result = await response.json();
    return result.status === "saved" || result.status === "cancelled" ? result.status : "";
  } catch (error) {
    return "";
  }
}

function downloadCsv(blob, fileName) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
}

function toCsvRow(values) {
  return values
    .map((value) => {
      const text = String(value ?? "");
      return `"${text.replaceAll('"', '""')}"`;
    })
    .join(",");
}

els.compareBtn.addEventListener("click", runCompare);
els.resetBtn.addEventListener("click", () => {
  els.leftFile.value = "";
  els.rightFile.value = "";
  updateFileLabel(els.leftFile);
  updateFileLabel(els.rightFile);
  runCompare();
});
els.exportBtn.addEventListener("click", exportCsv);
els.leftFile.addEventListener("change", () => updateFileLabel(els.leftFile));
els.rightFile.addEventListener("change", () => updateFileLabel(els.rightFile));
els.wireScale.addEventListener("change", runCompare);
els.statusFilter.addEventListener("change", () => {
  state.status = els.statusFilter.value;
  render();
});
els.searchInput.addEventListener("input", () => {
  state.search = els.searchInput.value;
  render();
});
els.categoryTabs.addEventListener("click", (event) => {
  const button = event.target.closest("button[data-category]");
  if (!button) return;
  state.category = button.dataset.category;
  for (const item of els.categoryTabs.querySelectorAll("button")) {
    item.classList.toggle("active", item === button);
  }
  render();
});

runCompare();
