const biDimensions = {
    month: "Tháng/năm", customer: "Khách hàng", staff: "Nhân viên kinh doanh",
    business: "Nhóm kinh doanh", category: "Nhóm vật tư", category1: "Nhóm vật tư 1", ptn: "Sản phẩm theo mã PTN",
    material: "Mã vật tư"
};
const biMeasures = { revenue: "Doanh thu thuần", quantity: "Sản lượng sau trả lại", orders: "Số đơn hàng", usage: "Số lượng sử dụng" };
const biTimeGrains = { day: "Ngày", month: "Tháng", quarter: "Quý", year: "Năm" };
const biMaterialFilterDimensions = ["ptn", "category", "category1", "material"];
const biStackableDimensions = ["business", "customer", "staff", "ptn", "material"];
let biBoard = null;
let biRows = [];
let biProductionRows = [];
let biOrderRows = [];
let biUsageRows = null;
let biOutstandingPurchaseRows = null;
let biPurchaseProposalRows = null;
let biPurchaseProposalAvailable = null;
let biSupplyPromise = null;
let biSupplyError = "";
let biMaterials = {};
let biStockRows = null;
let biStockUpdatedAt = "";
let biStockPromise = null;
let biStockError = "";
let biStockLoadedSkuCodes = new Set();
let biStockLoadedPtnCodes = new Set();
let biStockAggregatedPtnCodes = new Set();
let biWidgetCodeRegistry = { sku: new Set(), ptn: new Set(), supplySku: new Set() };
let biSupplyLoadedCodeKey = null;
let biOwner = null;
let biGeneration = 0;
let biBusy = false;
let biDirty = false;
let biEditing = null;
let biCharts = [];
let biUsageTableIds = [];
let biUsageDetailTrigger = null;
let biUsageDetailExport = null;
let biFilterMatches = [];
let biFilterActive = -1;
let biMaterialFilterOptionCache = {};

function biOpenUsageDetail(section, title, trigger, exportDetails) {
    const modal = document.getElementById("biUsageDetailModal");
    const host = document.getElementById("biUsageDetailHost");
    document.getElementById("biUsageDetailTitle").textContent = `Chi tiết sử dụng theo PTN — ${title}`;
    host.innerHTML = "";
    host.appendChild(section);
    biUsageDetailTrigger = trigger;
    biUsageDetailExport = exportDetails;
    modal.classList.remove("hidden");
    const search = section.querySelector('input[type="search"]');
    if (search) search.focus();
}

function biCloseUsageDetail() {
    const modal = document.getElementById("biUsageDetailModal");
    const host = document.getElementById("biUsageDetailHost");
    modal.classList.add("hidden");
    host.innerHTML = "";
    const trigger = biUsageDetailTrigger;
    biUsageDetailTrigger = null;
    biUsageDetailExport = null;
    if (trigger && document.contains(trigger)) trigger.focus();
}

function biExportUsageDetail() {
    if (!biUsageDetailExport) throw new Error("Không có dữ liệu chi tiết để xuất.");
    try {
        requireXlsx();
        const { tableId, fallbackUnit, formatQuantity } = biUsageDetailExport;
        const columns = ["period", "ptn", "name", "productionQuantity", "usageQuantity"];
        const labels = {
            period: "Thời gian",
            ptn: "Mã SP",
            name: "Tên SP",
            productionQuantity: "SL TP SX (theo LSX)",
            usageQuantity: "SL sử dụng NVL"
        };
        const table = dtExportTable(tableId, columns, (row, column) => {
            if (column === "productionQuantity") {
                return `${formatQuantity(row.productionQuantity)} (${row.productionUnit || "Chưa có ĐVT"})`;
            }
            if (column === "usageQuantity") {
                return `${formatQuantity(row.usageQuantity)} (${row.usageUnit || fallbackUnit})`;
            }
            return row[column];
        }, labels);
        const workbook = XLSX.utils.book_new();
        const sheet = XLSX.utils.aoa_to_sheet([table.headers, ...table.rows]);
        sheet["!cols"] = table.headers.map((header, index) => {
            let width = String(header).length;
            table.rows.forEach(row => { width = Math.max(width, String(row[index] ?? "").length); });
            width += 2;
            return { wch: Math.min(60, width) };
        });
        XLSX.utils.book_append_sheet(workbook, sheet, "Chi_tiet_su_dung_PTN");
        XLSX.writeFile(workbook, "PEROMA_Chi_tiet_su_dung_theo_PTN.xlsx");
    } catch (error) {
        reportDataError("Lỗi xuất chi tiết sử dụng B.I", error);
    }
}

function biSetStatus(message) {
    document.getElementById("biStatus").textContent = message;
}

function biToday() {
    const now = new Date();
    return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`;
}

function biDateAfterDays(days) {
    if (!Number.isSafeInteger(days) || days < 0) throw new Error("Số ngày xem phải là số nguyên không âm.");
    const date = new Date(`${biToday()}T00:00:00`);
    date.setDate(date.getDate() + days);
    if (!Number.isFinite(date.getTime())) throw new Error("Số ngày xem vượt quá phạm vi ngày hợp lệ.");
    return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
}

function biReadDaysAhead() {
    const value = document.getElementById("biDaysAhead").value.trim();
    if (!/^\d+$/.test(value)) throw new Error("Số ngày xem phải là số nguyên không âm.");
    const days = Number(value);
    biDateAfterDays(days);
    return days;
}

function biSetBusy(busy) {
    biBusy = busy;
    document.querySelectorAll("#screen-bi button, #screen-bi input").forEach(element => { element.disabled = busy; });
}

function biReset() {
    biGeneration++;
    biCloseUsageDetail();
    biDisposeUsageTables();
    biCharts.forEach(chart => chart.destroy());
    biCharts = [];
    biBoard = null;
    biRows = [];
    biProductionRows = [];
    biOrderRows = [];
    biUsageRows = null;
    biOutstandingPurchaseRows = null;
    biPurchaseProposalRows = null;
    biPurchaseProposalAvailable = null;
    biSupplyPromise = null;
    biSupplyError = "";
    biSupplyLoadedCodeKey = null;
    biMaterials = {};
    biClearStockCache();
    biWidgetCodeRegistry = { sku: new Set(), ptn: new Set(), supplySku: new Set() };
    biMaterialFilterOptionCache = {};
    biOwner = null;
    biDirty = false;
    biSetBusy(false);
    const stockButton = document.getElementById("biRefreshData");
    stockButton.disabled = false;
    stockButton.classList.remove("bg-blue-700");
    stockButton.classList.add("bg-blue-600");
    stockButton.innerHTML = '<i class="fa-solid fa-arrows-rotate"></i><span>Tải dữ liệu</span>';
    document.getElementById("biWidgets").innerHTML = "";
    document.getElementById("biEditor").classList.add("hidden");
    document.getElementById("biFrom").value = "";
    document.getElementById("biTo").value = "";
    document.getElementById("biDaysAhead").value = "0";
    biSetStatus("Chưa tải bảng.");
}

function biClearStockCache() {
    biStockRows = null;
    biStockUpdatedAt = "";
    biStockPromise = null;
    biStockError = "";
    biStockLoadedSkuCodes = new Set();
    biStockLoadedPtnCodes = new Set();
    biStockAggregatedPtnCodes = new Set();
}

function biHasUnsavedChanges() {
    return !!biBoard && (biDirty || document.getElementById("biFrom").value !== biBoard.from ||
        document.getElementById("biTo").value !== biBoard.to ||
        document.getElementById("biDaysAhead").value !== String(biBoard.daysAhead) ||
        !document.getElementById("biEditor").classList.contains("hidden"));
}

window.addEventListener("beforeunload", event => {
    if (biHasUnsavedChanges()) { event.preventDefault(); event.returnValue = ""; }
});

async function biOpen() {
    if (!currentUser || !getSessionToken()) return openAuthModal();
    if (biBoard && biOwner === currentUser.useremail) {
        if (biStockPromise) await biStockPromise;
        biClearStockCache();
        if (biBoard.autoTo && biBoard.to !== biDateAfterDays(biBoard.daysAhead) &&
            document.getElementById("biFrom").value === biBoard.from &&
            document.getElementById("biTo").value === biBoard.to &&
            document.getElementById("biDaysAhead").value === String(biBoard.daysAhead)) {
            document.getElementById("biTo").value = biDateAfterDays(biBoard.daysAhead);
            await biApplyDates(true);
        } else {
            biRender();
        }
        return;
    }
    await biLoadBoard();
}

async function biLoadBoard() {
    if (biBusy) return;
    if (biHasUnsavedChanges() && !confirm("Tải lại sẽ bỏ các thay đổi chưa lưu. Tiếp tục?")) return;
    const generation = ++biGeneration;
    const token = getSessionToken();
    biOwner = currentUser.useremail;
    biCharts.forEach(chart => chart.destroy());
    biCharts = [];
    biRows = [];
    biProductionRows = [];
    biOrderRows = [];
    biUsageRows = null;
    biOutstandingPurchaseRows = null;
    biPurchaseProposalRows = null;
    biPurchaseProposalAvailable = null;
    biSupplyPromise = null;
    biSupplyError = "";
    biSupplyLoadedCodeKey = null;
    biClearStockCache();
    biWidgetCodeRegistry = { sku: new Set(), ptn: new Set(), supplySku: new Set() };
    biMaterialFilterOptionCache = {};
    biBoard = null;
    document.getElementById("biWidgets").innerHTML = "";
    document.getElementById("biEditor").classList.add("hidden");
    biSetBusy(true);
    biSetStatus("Đang tải bảng phân tích...");
    try {
        const [board, materials] = await Promise.all([
            api("getBiBoard", token), api("getData", token, "danh_muc_vat_tu")
        ]);
        if (generation !== biGeneration) return;
        if (!board || !Number.isInteger(board.revision) || !Array.isArray(board.widgets)) throw new Error("Bảng B.I trả về không hợp lệ.");
        if (!materials || materials.status !== "success" || !Array.isArray(materials.data)) throw new Error("Danh mục vật tư trả về không hợp lệ.");
        biMaterials = Object.fromEntries(materials.data.map(material => [String(material.ma_vt || "").trim(), material]));
        const originalFrom = board.from;
        const originalTo = board.to;
        const originalAutoTo = board.autoTo;
        const originalDaysAhead = board.daysAhead;
        if (!board.from) board.from = getDateInput("fromDate");
        board.daysAhead = board.daysAhead === undefined ? 0 : board.daysAhead;
        board.autoTo = board.autoTo !== false || !board.to;
        if (board.autoTo) board.to = biDateAfterDays(board.daysAhead);
        const needsAutoSave = board.revision === 0 || board.from !== originalFrom ||
            board.to !== originalTo || board.autoTo !== originalAutoTo || board.daysAhead !== originalDaysAhead;
        biBoard = board;
        document.getElementById("biFrom").value = board.from;
        document.getElementById("biTo").value = board.to;
        document.getElementById("biDaysAhead").value = String(board.daysAhead);
        document.getElementById("biDaysAhead").disabled = false;
        biDirty = false;
        await biLoadRows(generation);
        if (generation !== biGeneration) return;
        if (needsAutoSave) {
            biDirty = true;
            biSetStatus("Đang tự lưu khoảng ngày cho bảng B.I...");
            try {
                await biPersistBoard(generation);
                if (generation !== biGeneration) return;
                biSetStatus("Đã tự lưu khoảng ngày; các widget đã cập nhật.");
            } catch (error) {
                if (generation !== biGeneration) return;
                biSetStatus("Dữ liệu đã tải nhưng tự lưu khoảng ngày thất bại; hãy chọn Lưu bảng để thử lại.");
                reportDataError("Lỗi tự lưu bảng B.I", error);
            }
        }
    } catch (error) {
        if (generation !== biGeneration) return;
        biBoard = null;
        biSetStatus("Không tải được bảng B.I. Hãy chọn Tải lại bảng.");
        reportDataError("Lỗi tải bảng B.I", error);
    } finally {
        if (generation === biGeneration) biSetBusy(false);
    }
}

async function biLoadRows(generation) {
    const from = document.getElementById("biFrom").value;
    const to = document.getElementById("biTo").value;
    if (!from || !to || from > to) throw new Error("Khoảng ngày B.I không hợp lệ.");
    biSetStatus("Đang tải dữ liệu bán hàng và lệnh sản xuất...");
    const [salesRows, returnRows, productionRows, orderRows] = await Promise.all([
        loadPartitioned("ban_hang_so2", from, to, false, true),
        loadPartitioned("ban_hang_tra_lai_so4", from, to, false, true),
        loadPartitioned("lenh_san_xuat", from, to, false, true),
        loadPartitioned("don_hang_ban", from, to, false, true, "ngay_giao_hang")
    ]);
    if (generation !== biGeneration) return;
    const rows = window.erpBuildSalesReportRows(salesRows, returnRows);
    biRows = rows;
    biProductionRows = productionRows;
    biOrderRows = orderRows.map(row => ({ ...row, ma_ptn: ptnOf(row) }));
    biUsageRows = null;
    biOutstandingPurchaseRows = null;
    biPurchaseProposalRows = null;
    biPurchaseProposalAvailable = null;
    biSupplyPromise = null;
    biSupplyError = "";
    biSupplyLoadedCodeKey = null;
    if (biBoard.from !== from || biBoard.to !== to) biDirty = true;
    biBoard.from = from;
    biBoard.to = to;
    biRender();
    biSetStatus(`${salesRows.length.toLocaleString("vi-VN")} dòng bán hàng, ${returnRows.length.toLocaleString("vi-VN")} dòng trả lại, ${productionRows.length.toLocaleString("vi-VN")} dòng lệnh sản xuất; ${biDirty ? "có thay đổi chưa lưu." : "đã tải cấu hình."}`);
}

function biParseSupplyData(usageRows, purchaseSupplyResponse) {
    if (!Array.isArray(usageRows)) throw new Error("Lịch sử sử dụng trả về không hợp lệ.");
    if (!purchaseSupplyResponse || purchaseSupplyResponse.status !== "success" ||
        typeof purchaseSupplyResponse.available !== "boolean" || !Array.isArray(purchaseSupplyResponse.data)) {
        throw new Error("Dữ liệu đề xuất mua và đơn hàng mua trả về không hợp lệ.");
    }
    const normalizedUsageRows = usageRows.map(row => ({
        ...row,
        ma_ptn: ptnOf({ ma_vt: row.ma_spct })
    }));
    const purchaseSupplyRows = purchaseSupplyResponse.data.map((row, index) => {
        if (!row || !["proposal", "purchase"].includes(row.kind) ||
            typeof row.ma_vt !== "string" || typeof row.dvt !== "string" ||
            !/^\d{4}-\d{2}-\d{2}$/.test(String(row.ngay || "")) ||
            !Number.isFinite(Number(row.sl_de_xuat_cl)) ||
            !Number.isFinite(Number(row.sl_da_dat_hang_chua_ve_kho))) {
            throw new Error(`Dòng đề xuất mua/đơn hàng mua ${index + 1} không hợp lệ.`);
        }
        return {
            ...row,
            sl_de_xuat_cl: Number(row.sl_de_xuat_cl),
            sl_da_dat_hang_chua_ve_kho: Number(row.sl_da_dat_hang_chua_ve_kho)
        };
    });
    return {
        usageRows: normalizedUsageRows,
        proposalAvailable: purchaseSupplyResponse.available,
        proposalRows: purchaseSupplyRows.filter(row => row.kind === "proposal")
            .map(row => ({
                ma_vt: row.ma_vt, dvt: row.dvt,
                sl_de_xuat_cl: row.sl_de_xuat_cl, ngay_ct: row.ngay
            })),
        outstandingRows: purchaseSupplyRows.filter(row => row.kind === "purchase")
            .map(row => ({
                ma_vt: row.ma_vt, dvt: row.dvt,
                sl_da_dat_hang_chua_ve_kho: row.sl_da_dat_hang_chua_ve_kho, ngay_dk_ve: row.ngay
            }))
    };
}

function biLoadSupplyRows() {
    const supplyCodes = [...biWidgetCodeRegistry.supplySku].sort();
    const codeKey = JSON.stringify(supplyCodes);
    if (biUsageRows !== null && biSupplyLoadedCodeKey === codeKey) return null;
    if (biSupplyPromise || biSupplyError) return biSupplyPromise;
    const generation = biGeneration;
    const from = biBoard.from;
    const to = biBoard.to;
    const usageRowsPromise = biUsageRows !== null
        ? Promise.resolve(biUsageRows)
        : loadPartitioned("lich_su_su_dung", from, to, false, true);
    let retryWithCurrentCodes = false;
    let loadPromise;
    loadPromise = (async () => {
        try {
            const [usageRows, purchaseSupplyResponse] = await Promise.all([
                usageRowsPromise,
                api("getBiPurchaseSupplyRows", getSessionToken(), from, to, supplyCodes)
            ]);
            if (generation !== biGeneration) return;
            if (codeKey !== JSON.stringify([...biWidgetCodeRegistry.supplySku].sort())) {
                retryWithCurrentCodes = true;
                return;
            }
            const supplyData = biParseSupplyData(usageRows, purchaseSupplyResponse);
            if (biUsageRows === null) biUsageRows = supplyData.usageRows;
            biPurchaseProposalAvailable = supplyData.proposalAvailable;
            biPurchaseProposalRows = supplyData.proposalRows;
            biOutstandingPurchaseRows = supplyData.outstandingRows;
            biSupplyLoadedCodeKey = codeKey;
            biSupplyError = "";
            biRender();
            biSetStatus(`${biUsageRows.length.toLocaleString("vi-VN")} dòng lịch sử sử dụng, ${biOutstandingPurchaseRows.length.toLocaleString("vi-VN")} dòng đơn hàng mua còn lại, ${biPurchaseProposalRows.length.toLocaleString("vi-VN")} dòng đề xuất mua; dữ liệu cung ứng đã tải.`);
        } catch (error) {
            if (generation !== biGeneration) return;
            biSupplyError = error && error.message ? error.message : String(error);
            biRender();
            biSetStatus(`Không tải được dữ liệu cung ứng: ${biSupplyError}`);
            reportDataError("Lỗi tải dữ liệu cung ứng", error);
        } finally {
            if (generation === biGeneration && biSupplyPromise === loadPromise) {
                biSupplyPromise = null;
                if (retryWithCurrentCodes) {
                    const retryPromise = biLoadSupplyRows();
                    if (retryPromise) await retryPromise;
                }
            }
        }
    })();
    biSupplyPromise = loadPromise;
    return loadPromise;
}

function biLoadStock(throwOnError = false) {
    if (biStockPromise) return biStockPromise;
    const generation = biGeneration;
    const required = biWidgetCodeRegistry;
    const missingSkuCodes = [...required.sku].filter(code => !biStockLoadedSkuCodes.has(code));
    const missingPtnCodes = [...required.ptn].filter(code => !biStockLoadedPtnCodes.has(code));
    if (!missingSkuCodes.length && !missingPtnCodes.length) {
        if (biStockRows === null) {
            biStockRows = [];
            Promise.resolve().then(() => {
                if (generation === biGeneration) biRender();
            });
        }
        return null;
    }

    biStockError = "";
    let loadPromise;
    loadPromise = Promise.resolve().then(async () => {
        try {
            while (generation === biGeneration) {
                const currentRequired = biWidgetCodeRegistry;
                const groups = [
                    { stockBy: "sku", codes: [...currentRequired.sku].filter(code => !biStockLoadedSkuCodes.has(code)).sort() },
                    { stockBy: "ptn", codes: [...currentRequired.ptn].filter(code => !biStockLoadedPtnCodes.has(code)).sort() }
                ];
                if (groups.every(group => !group.codes.length)) break;
                for (const group of groups) {
                    for (let offset = 0; offset < group.codes.length; offset += 100) {
                        const codes = group.codes.slice(offset, offset + 100);
                        const response = await api("getBiStockRows", getSessionToken(), group.stockBy, codes);
                        if (generation !== biGeneration) return;
                        const stockData = biParseStockData(response);
                        if (biStockRows === null) biStockRows = [];
                        biStockRows.push(...stockData.rows);
                        const loadedCodes = group.stockBy === "sku" ? biStockLoadedSkuCodes : biStockLoadedPtnCodes;
                        codes.forEach(code => loadedCodes.add(code));
                        if (group.stockBy === "ptn") {
                            codes.forEach(code => biStockAggregatedPtnCodes.add(code));
                        }
                        biStockUpdatedAt = stockData.updatedAt;
                    }
                }
            }
            if (generation === biGeneration) biStockError = "";
        } catch (error) {
            if (generation !== biGeneration) return;
            biStockRows = null;
            biStockLoadedSkuCodes = new Set();
            biStockLoadedPtnCodes = new Set();
            biStockAggregatedPtnCodes = new Set();
            biStockUpdatedAt = "";
            biStockError = error && error.message ? error.message : String(error);
            biSetStatus(`Không tải được dữ liệu tồn kho: ${biStockError}`);
            if (throwOnError) throw error;
            reportDataError("Lỗi tải dữ liệu tồn kho", error);
        } finally {
            if (biStockPromise === loadPromise) {
                biStockPromise = null;
                if (biBoard) biRender();
            }
        }
    })();
    biStockPromise = loadPromise;
    return loadPromise;
}

function biBuildWidgetCodeRegistry() {
    const codes = { sku: new Set(), ptn: new Set(), supplySku: new Set() };
    if (!biBoard) return codes;
    biBoard.widgets.forEach(widget => {
        if (widget.measure === "usage") {
            const sku = String(widget.filter || "").trim();
            if (sku) {
                codes.sku.add(sku);
                codes.supplySku.add(sku);
            }
            return;
        }
        if (!widget.stockBy) return;
        const filter = searchableText(widget.filter);
        const visibleGroups = new Set(biAggregate(biRows, widget).result.map(group => String(group.key)));
        biRows.forEach(row => {
            if (row.__salesReturn && widget.measure === "quantity") return;
            const [key, label, code = ""] = biDimension(row, widget.dimension);
            if (!visibleGroups.has(String(key))) return;
            if (filter && !searchableText(`${label} ${key} ${code}`).includes(filter)) return;
            const stockCode = widget.stockBy === "sku"
                ? String(row.ma_vt || "").trim()
                : String(biDimension(row, "ptn")[0] || "").trim();
            if (stockCode) codes[widget.stockBy].add(stockCode);
        });
    });
    return codes;
}

function biParseStockData(response) {
    if (!response || response.status !== "success" || !Array.isArray(response.data)) {
        throw new Error("Dữ liệu tồn kho trả về không hợp lệ.");
    }
    const rows = response.data.map((row, index) => {
        if (!row || typeof row.ma_vt !== "string" || typeof row.ma_ptn !== "string" || typeof row.dvt !== "string") {
            throw new Error(`Dòng tồn kho ${index + 1} không hợp lệ.`);
        }
        const quantity = Number(row.ton_cuoi);
        if (!Number.isFinite(quantity)) throw new Error(`Dòng tồn kho ${index + 1} không hợp lệ.`);
        return { ma_vt: row.ma_vt, ma_ptn: row.ma_ptn, dvt: row.dvt, ton_cuoi: quantity };
    });
    return { rows, updatedAt: String(response.updatedAt || "") };
}

async function biRefreshData() {
    if (!biBoard || biBusy) return;
    if (!isAdmin()) return reportDataError("Không đủ quyền", new Error("Chỉ admin mới được tải mới dữ liệu từ SQL."));
    const generation = biGeneration;
    const button = document.getElementById("biRefreshData");
    const originalLabel = button.innerHTML;
    const originalClass = button.className;
    biSetBusy(true);
    button.classList.remove("bg-blue-600");
    button.classList.add("bg-blue-700");
    button.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i><span>Đang tải...</span>';
    biSetStatus("Đang tải dữ liệu tồn kho và cung ứng theo mã widget từ SQL...");
    let previousStock = null;
    let refreshSupplyPromise = null;
    try {
        if (biStockPromise) await biStockPromise;
        if (biSupplyPromise) await biSupplyPromise;
        const token = getSessionToken();
        previousStock = {
            rows: biStockRows,
            updatedAt: biStockUpdatedAt,
            loadedSkuCodes: biStockLoadedSkuCodes,
            loadedPtnCodes: biStockLoadedPtnCodes,
            aggregatedPtnCodes: biStockAggregatedPtnCodes,
            error: biStockError
        };
        biClearStockCache();
        const stockPromise = biLoadStock(true);
        const hasUsageWidgets = biBoard.widgets.some(widget => widget.measure === "usage");
        refreshSupplyPromise = hasUsageWidgets
            ? Promise.all([
                biUsageRows !== null
                    ? Promise.resolve(biUsageRows)
                    : loadPartitioned("lich_su_su_dung", biBoard.from, biBoard.to, false, true),
                api("getBiPurchaseSupplyRows", token, biBoard.from, biBoard.to, [...biWidgetCodeRegistry.supplySku])
            ])
            : Promise.resolve([[], { status: "success", available: false, data: [] }]);
        if (hasUsageWidgets) biSupplyPromise = refreshSupplyPromise;
        const [, [usageRows, purchaseSupplyResponse]] = await Promise.all([
            stockPromise || Promise.resolve(),
            refreshSupplyPromise
        ]);
        if (generation !== biGeneration) return;
        if (hasUsageWidgets) {
            const supplyData = biParseSupplyData(usageRows, purchaseSupplyResponse);
            biUsageRows = supplyData.usageRows;
            biPurchaseProposalAvailable = supplyData.proposalAvailable;
            biPurchaseProposalRows = supplyData.proposalRows;
            biOutstandingPurchaseRows = supplyData.outstandingRows;
            biSupplyLoadedCodeKey = JSON.stringify([...biWidgetCodeRegistry.supplySku].sort());
        } else {
            biUsageRows = null;
            biPurchaseProposalAvailable = null;
            biPurchaseProposalRows = [];
            biOutstandingPurchaseRows = [];
            biSupplyLoadedCodeKey = JSON.stringify([]);
        }
        biSupplyError = "";
        biRender();
        const updatedAt = biStockUpdatedAt ? ` Cập nhật: ${biStockUpdatedAt}.` : "";
        const stockCodeCount = biStockLoadedSkuCodes.size + biStockLoadedPtnCodes.size;
        biSetStatus(`Đã tải tồn kho cho ${stockCodeCount.toLocaleString("vi-VN")} mã SKU/Mã PTN; ${biPurchaseProposalRows.length.toLocaleString("vi-VN")} dòng đề xuất mua; ${biOutstandingPurchaseRows.length.toLocaleString("vi-VN")} dòng đơn hàng mua. Lịch sử sử dụng lấy từ các phân vùng tháng.${updatedAt}`);
    } catch (error) {
        if (generation !== biGeneration) return;
        if (previousStock) {
            biStockRows = previousStock.rows;
            biStockUpdatedAt = previousStock.updatedAt;
            biStockLoadedSkuCodes = previousStock.loadedSkuCodes;
            biStockLoadedPtnCodes = previousStock.loadedPtnCodes;
            biStockAggregatedPtnCodes = previousStock.aggregatedPtnCodes;
            biStockError = previousStock.error;
            biRender();
        }
        biSetStatus("Tải dữ liệu thất bại; dữ liệu trước đó vẫn được giữ.");
        reportDataError("Lỗi tải dữ liệu B.I", error);
    } finally {
        if (generation === biGeneration) {
            if (biSupplyPromise === refreshSupplyPromise) biSupplyPromise = null;
            biSetBusy(false);
            button.disabled = false;
            button.innerHTML = originalLabel;
            button.className = originalClass;
        }
    }
}

async function biApplyDates(autoSave = false) {
    if (!biBoard || biBusy) return;
    const generation = ++biGeneration;
    let rowsLoaded = false;
    biSetBusy(true);
    try {
        const daysAhead = biReadDaysAhead();
        const scheduledTo = biDateAfterDays(daysAhead);
        const to = document.getElementById("biTo").value;
        if (!to || !document.getElementById("biFrom").value || document.getElementById("biFrom").value > to) {
            throw new Error("Khoảng ngày B.I không hợp lệ.");
        }
        await biLoadRows(generation);
        if (generation !== biGeneration) return;
        rowsLoaded = true;
        if (biBoard.daysAhead !== daysAhead) biDirty = true;
        biBoard.daysAhead = daysAhead;
        const autoTo = to === scheduledTo;
        if (biBoard.autoTo !== autoTo) {
            biBoard.autoTo = autoTo;
            biDirty = true;
        }
        if (autoSave && biDirty) {
            biSetStatus("Đang tự lưu khoảng ngày và cấu hình widget...");
            await biPersistBoard(generation);
            if (generation !== biGeneration) return;
            biSetStatus("Đã áp dụng và tự lưu khoảng ngày; các widget đã cập nhật.");
        } else {
            biSetStatus(`Đã áp dụng khoảng ngày; ${biDirty ? "chọn Lưu bảng để lưu cấu hình." : "các widget đã cập nhật."}`);
        }
    } catch (error) {
        if (generation !== biGeneration) return;
        if (rowsLoaded) {
            biDirty = true;
            biSetStatus("Đã áp dụng ngày nhưng tự lưu thất bại; hãy chọn Lưu bảng để thử lại.");
            reportDataError("Lỗi tự lưu bảng B.I", error);
        } else {
            document.getElementById("biFrom").value = biBoard.from;
            document.getElementById("biTo").value = biBoard.to;
            document.getElementById("biDaysAhead").value = String(biBoard.daysAhead);
            document.getElementById("biDaysAhead").disabled = false;
            biSetStatus("Không tải được khoảng ngày mới; đang giữ dữ liệu khoảng ngày trước.");
            reportDataError("Lỗi tải dữ liệu B.I", error);
        }
    } finally {
        if (generation === biGeneration) biSetBusy(false);
    }
}

async function biPersistBoard(generation) {
    const saved = await api("saveBiBoard", getSessionToken(), biBoard, biBoard.revision);
    if (generation !== biGeneration) return false;
    biBoard = saved;
    biDirty = false;
    return true;
}

async function biSaveBoard() {
    if (!biBoard || biBusy) return;
    if (document.getElementById("biFrom").value !== biBoard.from || document.getElementById("biTo").value !== biBoard.to) {
        biSetStatus("Hãy áp dụng khoảng ngày trước khi lưu.");
        return;
    }
    try {
        if (biReadDaysAhead() !== biBoard.daysAhead) {
            biSetStatus("Hãy áp dụng số ngày xem trước khi lưu.");
            return;
        }
    } catch (error) {
        biSetStatus(error.message);
        return;
    }
    const generation = biGeneration;
    biSetBusy(true);
    biSetStatus("Đang lưu bảng...");
    try {
        await biPersistBoard(generation);
        if (generation !== biGeneration) return;
        biSetStatus("Đã lưu bảng B.I cho tài khoản hiện tại.");
    } catch (error) {
        if (generation !== biGeneration) return;
        biSetStatus("Lưu thất bại; thay đổi vẫn chưa được lưu.");
        reportDataError("Lỗi lưu bảng B.I", error);
    } finally {
        if (generation === biGeneration) biSetBusy(false);
    }
}

function biMaterialForRow(row) {
    const codes = [row.ma_ptn, ptnOf(row), row.ma_vt];
    for (const value of codes) {
        const code = String(value || "").trim();
        if (code && biMaterials[code]) return biMaterials[code];
    }
    return null;
}

function biDimension(row, dimension) {
    switch (dimension) {
        case "month": return [String(row.ngay_ct || "").slice(0, 7), String(row.ngay_ct || "").slice(0, 7)];
        case "customer": return [String(row.ma_kh || row.ten_kh || ""), `${row.ten_kh || "(Chưa có tên khách hàng)"}${row.ma_kh ? ` — ${row.ma_kh}` : ""}`];
        case "staff": return [String(row.ten_nvkd || row.ma_nhomkd || ""), String(row.ten_nvkd || row.ma_nhomkd || "(Chưa có nhân viên)")];
        case "business": { const code = businessGroupOf(row); return [code, businessGroupLabel(code)]; }
        case "category": { const m = biMaterialForRow(row); const label = m && (m.ten_nhvt || m.ma_nhvt) || "Chưa phân nhóm"; return [label, label, m && m.ma_nhvt || ""]; }
        case "category1": { const m = biMaterialForRow(row); const label = m && (m.ten_nhvt1 || m.ma_nhvt1) || "Chưa phân nhóm"; return [label, label, m && m.ma_nhvt1 || ""]; }
        case "ptn": {
            const code = row.ma_spct !== undefined
                ? String(row.ma_ptn || ptnOf({ ma_vt: row.ma_spct })).trim()
                : String(row.ma_ptn || ptnOf(row)).trim();
            const productCode = code || "(Không có mã PTN)";
            const material = biMaterials[code];
            const name = row.ma_spct !== undefined ? row.ten_spct : material && material.ten_vt;
            return [productCode, `${name || (material && material.ten_vt) || "Không tìm thấy tên trong danh mục"} — ${productCode}`];
        }
        case "material": {
            const code = String(row.ma_vt || "").trim();
            const material = biMaterials[code];
            return [code, `${material && material.ten_vt || row.ten_vt || "Không tìm thấy tên trong danh mục"} — ${code || "(Không có mã vật tư)"}`, code];
        }
        default: throw new Error("Chiều phân tích không hợp lệ.");
    }
}

function biUsageMaterialMatches(row, filter) {
    if (!filter) return true;
    const code = String(row.ma_vt || "").trim();
    const material = biMaterials[code];
    return searchableText(`${material && material.ten_vt || row.ten_vt || ""} ${code}`)
        .includes(searchableText(filter));
}

function biIsReworkUsageRow(row) {
    const materialCode = String(row.ma_vt || "").trim().toUpperCase();
    const productCode = String(row.ma_spct || "").trim().toUpperCase();
    return Boolean(materialCode && productCode && materialCode === productCode);
}

function biPeriod(row, grain, dateField = "ngay_ct") {
    const date = String(row[dateField] || "").slice(0, 10);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return "";
    if (grain === "day") return date;
    if (grain === "month") return date.slice(0, 7);
    if (grain === "year") return date.slice(0, 4);
    if (grain === "quarter") return `${date.slice(0, 4)}-Q${Math.ceil(Number(date.slice(5, 7)) / 3)}`;
    throw new Error("Chiều thời gian không hợp lệ.");
}

function biPeriodsForRange(from, to, grain) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to) || from > to) {
        throw new Error("Khoảng ngày B.I không hợp lệ.");
    }
    if (grain === "day") {
        const date = new Date(`${from}T00:00:00Z`);
        const end = new Date(`${to}T00:00:00Z`);
        const periods = [];
        while (date <= end) {
            periods.push(date.toISOString().slice(0, 10));
            date.setUTCDate(date.getUTCDate() + 1);
        }
        return periods;
    }
    const [fromYear, fromMonth] = from.split("-").map(Number);
    const [toYear, toMonth] = to.split("-").map(Number);
    const periods = [];
    if (grain === "month") {
        for (let year = fromYear, month = fromMonth; year < toYear || year === toYear && month <= toMonth;) {
            periods.push(`${year}-${String(month).padStart(2, "0")}`);
            if (++month > 12) { month = 1; year++; }
        }
        return periods;
    }
    if (grain === "quarter") {
        let year = fromYear;
        let month = Math.floor((fromMonth - 1) / 3) * 3 + 1;
        while (year < toYear || year === toYear && month <= toMonth) {
            periods.push(`${year}-Q${Math.ceil(month / 3)}`);
            month += 3;
            if (month > 12) { month -= 12; year++; }
        }
        return periods;
    }
    if (grain === "year") {
        for (let year = fromYear; year <= toYear; year++) periods.push(String(year));
        return periods;
    }
    throw new Error("Chiều thời gian không hợp lệ.");
}

function biAggregate(rows, widget) {
    const groups = new Map();
    const stackDimension = biStackableDimensions.includes(widget.dimension) && widget.chart === "stack" ? widget.stackDimension : "";
    const addBreakdownValue = (breakdown, row, value, order) => {
        if (widget.measure === "orders") {
            breakdown.orders.add(order);
        } else {
            breakdown.value += Number(value);
            if (widget.measure === "quantity" || widget.measure === "usage") {
                const material = biMaterials[ptnOf(row)];
                const unit = widget.measure === "usage"
                    ? String(row.dvt || "").trim()
                    : material && String(material.dvt || "").trim();
                if (unit) breakdown.units.add(unit);
            }
        }
    };
    let invalid = 0;
    rows.forEach(row => {
        if (row.__salesReturn && (widget.measure === "orders" || widget.measure === "quantity")) return;
        if (widget.measure === "usage" && biIsReworkUsageRow(row)) return;
        const [key, label, code = ""] = biDimension(row, widget.dimension);
        if (widget.measure === "usage"
            ? !biUsageMaterialMatches(row, widget.filter)
            : widget.filter && !searchableText(`${label} ${key} ${code}`).includes(searchableText(widget.filter))) return;
        const [stackKey, stackLabel] = stackDimension ? biDimension(row, stackDimension) : [];
        const value = widget.measure === "quantity" ? row.sl_ban_sau_tra_lai
            : widget.measure === "usage" ? row.sl_xuat : window.erpNetRevenue(row);
        const order = String(row.so_ct || "").trim();
        if (widget.measure === "orders" ? !order : value == null || String(value).trim() === "" || !Number.isFinite(Number(value))) {
            invalid++;
            return;
        }
        const period = widget.timeGrain ? biPeriod(row, widget.timeGrain) : "";
        if (widget.timeGrain && !period) { invalid++; return; }
        let group = groups.get(key);
        if (!group) {
            group = { key, label, value: 0, orders: new Set(), periods: new Map(), units: new Set() };
            if (stackDimension) group.breakdowns = new Map();
            groups.set(key, group);
        }
        if (widget.measure === "orders") {
            group.orders.add(order);
        } else {
            group.value += Number(value);
            if (widget.measure === "usage") {
                const unit = String(row.dvt || "").trim();
                if (unit) group.units.add(unit);
            }
        }
        if (stackDimension) {
            let breakdown = group.breakdowns.get(stackKey);
            if (!breakdown) {
                breakdown = { key: stackKey, label: stackLabel, value: 0, orders: new Set(), units: new Set() };
                group.breakdowns.set(stackKey, breakdown);
            }
            addBreakdownValue(breakdown, row, value, order);
        }
        if (period) {
            if (!group.periods.has(period)) {
                const cell = { value: 0, orders: new Set() };
                if (stackDimension) cell.breakdowns = new Map();
                group.periods.set(period, cell);
            }
            const cell = group.periods.get(period);
            if (widget.measure === "orders") cell.orders.add(order); else cell.value += Number(value);
            if (stackDimension) {
                let breakdown = cell.breakdowns.get(stackKey);
                if (!breakdown) {
                    breakdown = { key: stackKey, label: stackLabel, value: 0, orders: new Set(), units: new Set() };
                    cell.breakdowns.set(stackKey, breakdown);
                }
                addBreakdownValue(breakdown, row, value, order);
            }
        }
    });
    let result = [...groups.values()];
    if (widget.measure === "orders") result.forEach(group => {
        group.value = group.orders.size;
        group.periods.forEach(cell => { cell.value = cell.orders.size; });
    });
    const totalUsage = widget.measure === "usage" ? {
        value: result.reduce((sum, group) => sum + group.value, 0),
        units: [...new Set(result.flatMap(group => [...group.units]))]
    } : null;
    const usageByPeriod = widget.measure === "usage" ? new Map() : null;
    if (usageByPeriod) result.forEach(group => group.periods.forEach((cell, period) => {
        usageByPeriod.set(period, (usageByPeriod.get(period) || 0) + cell.value);
    }));
    if (stackDimension) result.forEach(group => {
        const finalizeBreakdowns = breakdowns => breakdowns.forEach(breakdown => {
            if (widget.measure === "orders") breakdown.value = breakdown.orders.size;
            if (widget.measure === "quantity" || widget.measure === "usage") breakdown.unit = breakdown.units.size === 1
                ? [...breakdown.units][0] : breakdown.units.size ? "Nhiều ĐVT" : "Chưa có ĐVT PTN";
        });
        finalizeBreakdowns(group.breakdowns);
        group.periods.forEach(cell => finalizeBreakdowns(cell.breakdowns));
    });
    result.sort((a, b) => b.value - a.value || a.label.localeCompare(b.label, "vi"));
    if (widget.limit) result = result.slice(0, widget.limit);
    if (widget.dimension === "month") result.sort((a, b) => a.key.localeCompare(b.key));
    if (widget.measure === "quantity") result.forEach(group => {
        const material = biMaterials[group.key];
        group.unit = material && String(material.dvt || "").trim() || "Chưa có ĐVT PTN";
    });
    if (widget.measure === "usage") result.forEach(group => {
        group.unit = group.units.size === 1 ? [...group.units][0] : group.units.size ? "Nhiều ĐVT" : "Chưa có ĐVT";
    });
    return { result, invalid, totalUsage, usageByPeriod };
}

function biProductionSummary(result, widget) {
    const empty = { remaining: 0, unit: "Chưa có ĐVT" };
    if (widget.measure !== "quantity" || !widget.timeGrain || !result.length) return empty;

    const visibleDimensions = new Set(result.map(group => String(group.key)));
    const totalsByCode = new Map();
    const units = new Set();
    const zeroUnits = new Set();
    biProductionRows.forEach(row => {
        const [dimensionKey] = biDimension(row, widget.dimension);
        if (!visibleDimensions.has(String(dimensionKey))) return;
        const code = widget.stockBy === "sku" ? String(row.ma_vt || "").trim() : ptnOf(row);
        if (!code) return;
        const remaining = window.erpProductionRemaining(row);
        if (Number.isFinite(remaining)) {
            totalsByCode.set(code, (totalsByCode.get(code) || 0) + remaining);
            const unit = String(row.dvt || "").trim().toLocaleUpperCase("vi");
            if (unit) (remaining === 0 ? zeroUnits : units).add(unit);
        }
    });
    const totalUnits = units.size ? units : zeroUnits;
    return {
        remaining: [...totalsByCode.values()].reduce((sum, value) => sum + value, 0),
        unit: totalUnits.size === 1 ? [...totalUnits][0] : totalUnits.size ? "Nhiều ĐVT" : "Chưa có ĐVT"
    };
}

function biProductionRemainingValue(production) {
    const value = production.remaining.toLocaleString("vi-VN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    return `${value} (${production.unit})`;
}

function biProductionRemainingLabel(production) {
    return `SL SX còn lại: ${biProductionRemainingValue(production)}`;
}

function biAverageSalesSummary(result, widget, totalUsage = null, usageByPeriod = null) {
    const empty = { average: 0, unit: "Chưa có ĐVT" };
    const hasUsageTotal = widget.measure === "usage" && totalUsage;
    if (!["quantity", "usage"].includes(widget.measure) || !widget.timeGrain || (!result.length && !hasUsageTotal)) return empty;
    const units = new Set(widget.measure === "usage" && totalUsage
        ? totalUsage.units
        : result.map(group => String(group.unit || "").trim()).filter(Boolean));
    const periodTotals = new Map();
    if (widget.measure === "usage" && usageByPeriod instanceof Map) {
        usageByPeriod.forEach((value, period) => periodTotals.set(period, Number(value)));
    } else {
        result.forEach(group => group.periods.forEach((cell, period) => {
            periodTotals.set(period, (periodTotals.get(period) || 0) + Number(cell.value || 0));
        }));
    }
    const activePeriods = [...periodTotals.values()].filter(value => Number.isFinite(value) && value > 0);
    return {
        average: activePeriods.length ? activePeriods.reduce((sum, value) => sum + value, 0) / activePeriods.length : 0,
        unit: units.size === 1 ? [...units][0] : units.size ? "Nhiều ĐVT" : "Chưa có ĐVT"
    };
}

function biMovingAverageSeries(periods, periodTotals) {
    const windowSize = 6;
    return periods.map((period, index) => {
        const start = Math.max(0, index - windowSize + 1);
        let sum = 0;
        let count = 0;
        for (let cursor = start; cursor <= index; cursor += 1) {
            const value = periodTotals instanceof Map
                ? Number(periodTotals.get(periods[cursor]) || 0)
                : Number(periods[cursor] || 0);
            if (Number.isFinite(value)) {
                sum += value;
                count += 1;
            }
        }
        return count ? sum / count : 0;
    });
}

function biMovingAverageLabel(widget) {
    return widget.measure === "usage" ? "MA 6 kỳ - BQ sử dụng" : "MA 6 kỳ - SL BQ BH";
}

function biRenderUsageReport(content, widget, result, totalUsage, usageByPeriod, widgetIndex) {
    const periods = widget.timeGrain
        ? biPeriodsForRange(biBoard.from, biBoard.to, widget.timeGrain)
        : ["Toàn khoảng"];
    const purchaseOrders = biOutstandingPurchaseSummary(result, widget);
    const purchaseProposals = biPurchaseProposalSummary(result, widget);
    const stockWidget = { ...widget, stockBy: "sku" };
    const stockTotals = biStockTotals(stockWidget);
    const material = biMaterials[String(widget.filter || "").trim()];
    const fallbackUnit = String(material && material.dvt || "").trim() || "Chưa có ĐVT";
    const usageUnit = totalUsage.units.length === 1 ? totalUsage.units[0]
        : totalUsage.units.length ? "Nhiều ĐVT" : fallbackUnit;
    const formatQuantity = value => Number(value || 0).toLocaleString("vi-VN", {
        minimumFractionDigits: 2, maximumFractionDigits: 2
    });
    const totalLabel = (label, value, unit) => `${label} (${formatQuantity(value)} (${unit}))`;
    const periodValue = (values, period) => widget.timeGrain
        ? values.periods.get(period) || 0
        : values.quantity || 0;
    const averageSummary = biAverageSalesSummary([], widget, totalUsage, usageByPeriod);
    const average = {
        ...averageSummary,
        unit: averageSummary.unit === "Chưa có ĐVT" ? usageUnit : averageSummary.unit
    };
    const movingAverageData = biMovingAverageSeries(periods, usageByPeriod);
    const datasets = [{
        label: totalLabel("Tổng sử dụng", totalUsage.value, usageUnit),
        tooltipLabel: "Tổng sử dụng", unit: usageUnit,
        data: periods.map(period => widget.timeGrain ? usageByPeriod.get(period) || 0 : totalUsage.value),
        borderColor: "#2563eb", backgroundColor: "#2563eb", pointRadius: 2, tension: 0.15, fill: false
    }];
    if (biStockRows !== null) {
        const visibleStock = stockTotals.length ? stockTotals : [{ unit: fallbackUnit, value: 0 }];
        visibleStock.forEach((stock, index) => datasets.push({
            label: totalLabel("Tồn kho", stock.value, stock.unit),
            tooltipLabel: "Tồn kho hiện tại", unit: stock.unit,
            data: periods.map(() => stock.value),
            borderColor: ["#dc2626", "#d97706", "#7c3aed", "#0891b2"][index % 4],
            backgroundColor: ["#dc2626", "#d97706", "#7c3aed", "#0891b2"][index % 4],
            borderDash: [6, 4], pointRadius: 0, tension: 0, fill: false
        }));
    }
    if (biPurchaseProposalAvailable === true) datasets.push({
        label: totalLabel("Đề xuất mua", purchaseProposals.quantity,
            purchaseProposals.unit === "Chưa có ĐVT" ? fallbackUnit : purchaseProposals.unit),
        tooltipLabel: "Đề xuất mua theo ngày chứng từ",
        unit: purchaseProposals.unit === "Chưa có ĐVT" ? fallbackUnit : purchaseProposals.unit,
        data: periods.map(period => periodValue(purchaseProposals, period)),
        borderColor: "#0891b2", backgroundColor: "#0891b2", borderDash: [2, 4],
        pointRadius: 2, tension: 0.15, fill: false
    });
    datasets.push({
        label: totalLabel("Đơn hàng mua", purchaseOrders.quantity,
            purchaseOrders.unit === "Chưa có ĐVT" ? fallbackUnit : purchaseOrders.unit),
        tooltipLabel: "Đơn hàng mua theo ngày dự kiến về",
        unit: purchaseOrders.unit === "Chưa có ĐVT" ? fallbackUnit : purchaseOrders.unit,
        data: periods.map(period => periodValue(purchaseOrders, period)),
        borderColor: "#7c3aed", backgroundColor: "#7c3aed", borderDash: [3, 3],
        pointRadius: 2, tension: 0.15, fill: false
    });
    if (widget.timeGrain) datasets.push({
        label: `BQ sử dụng (${formatQuantity(average.average)} ${average.unit}/${biTimeGrains[widget.timeGrain].toLocaleLowerCase("vi")})`,
        tooltipLabel: "BQ sử dụng",
        unit: average.unit,
        data: periods.map(() => average.average),
        borderColor: "#f97316", backgroundColor: "#f97316", borderDash: [5, 3],
        pointRadius: 0, tension: 0, fill: false
    });
    if (widget.timeGrain) datasets.push({
        label: `MA 6 kỳ - BQ sử dụng (${formatQuantity(movingAverageData[movingAverageData.length - 1] || 0)} ${average.unit}/${biTimeGrains[widget.timeGrain].toLocaleLowerCase("vi")})`,
        tooltipLabel: "MA 6 kỳ - BQ sử dụng",
        unit: average.unit,
        data: movingAverageData,
        borderColor: "#9333ea", backgroundColor: "#9333ea", borderDash: [2, 2],
        pointRadius: 2, tension: 0.15, fill: false
    });
    const chartHeading = document.createElement("h4");
    chartHeading.className = "mb-2 text-sm font-semibold text-slate-700";
    chartHeading.textContent = "Tổng sử dụng và cung ứng theo thời gian";
    content.appendChild(chartHeading);
    for (let offset = 0; offset < periods.length; offset += 60) {
        const labels = periods.slice(offset, offset + 60);
        const wrap = document.createElement("div");
        wrap.className = "relative w-full h-72";
        const canvas = document.createElement("canvas");
        canvas.setAttribute("role", "img");
        canvas.setAttribute("aria-label", widget.title);
        wrap.appendChild(canvas);
        content.appendChild(wrap);
        biCharts.push(new Chart(canvas.getContext("2d"), {
            type: "line",
            data: {
                labels,
                datasets: datasets.map(dataset => ({ ...dataset, data: dataset.data.slice(offset, offset + 60) }))
            },
            options: {
                responsive: true, maintainAspectRatio: false,
                scales: { x: { title: { display: true, text: widget.timeGrain ? biTimeGrains[widget.timeGrain] : "Khoảng ngày" } } },
                plugins: { tooltip: { callbacks: { label: item => {
                    const dataset = item.dataset;
                    const value = formatQuantity(item.raw);
                    return `${dataset.tooltipLabel}: ${value} (${dataset.unit})`;
                } } } }
            }
        }));
    }

    const selectedPtns = new Set(result.map(group => String(group.key)));
    const detailRows = new Map();
    const productionGroups = new Map();
    (biUsageRows || []).forEach(row => {
        if (!biUsageMaterialMatches(row, widget.filter)) return;
        const ptn = String(row.ma_ptn || ptnOf({ ma_vt: row.ma_spct })).trim();
        if (!selectedPtns.has(ptn)) return;
        const period = widget.timeGrain ? biPeriod(row, widget.timeGrain) : "Toàn khoảng";
        if (!period) return;
        const key = JSON.stringify([period, ptn]);
        let detail = detailRows.get(key);
        if (!detail) {
            detail = {
                period, ptn, name: String(row.ten_spct || "").trim(),
                productionQuantity: 0, productionUnit: String(row.dvt_lsx || "").trim(),
                usageQuantity: 0, usageUnit: String(row.dvt || "").trim()
            };
            detailRows.set(key, detail);
        }
        if (!detail.name && row.ten_spct) detail.name = String(row.ten_spct).trim();
        if (!biIsReworkUsageRow(row)) {
            const usage = Number(row.sl_xuat);
            if (Number.isFinite(usage)) detail.usageQuantity += usage;
        }
        const production = Number(row.so_luong_lsx);
        if (!Number.isFinite(production)) return;
        const productCode = String(row.ma_spct || "").trim() || ptn;
        const productionOrder = String(row.so_lsx || row.stt_rec_lsx || "").trim();
        const productionKey = JSON.stringify([period, productCode, productionOrder, production]);
        if (!productionGroups.has(productionKey)) {
            productionGroups.set(productionKey, {
                period, ptn, quantity: production,
                unit: String(row.dvt_lsx || "").trim()
            });
        }
    });
    productionGroups.forEach(group => {
        const detail = detailRows.get(JSON.stringify([group.period, group.ptn]));
        if (!detail) return;
        detail.productionQuantity += group.quantity;
        if (!detail.productionUnit && group.unit) detail.productionUnit = group.unit;
    });
    const periodOrder = new Map(periods.map((period, index) => [period, index]));
    const rows = [...detailRows.values()].sort((a, b) =>
        (periodOrder.get(a.period) || 0) - (periodOrder.get(b.period) || 0) ||
        a.ptn.localeCompare(b.ptn, "vi", { numeric: true }));
    const tableId = `biUsageDetails-${widgetIndex}`;
    const tbodyId = `${tableId}-body`;
    const tableSection = document.createElement("section");
    const search = document.createElement("input");
    search.type = "search";
    search.placeholder = "Tìm thời gian, mã hoặc tên sản phẩm...";
    search.setAttribute("aria-label", "Tìm chi tiết sử dụng theo PTN");
    search.className = "mb-2 w-full max-w-sm rounded-lg border border-slate-300 px-3 py-2 text-xs";
    const table = document.createElement("table");
    table.className = "min-w-full text-xs text-left";
    table.innerHTML = `<thead class="sticky top-0 bg-slate-50"><tr>
        <th class="p-2 whitespace-nowrap">Thời gian</th><th class="p-2 whitespace-nowrap">Mã SP</th>
        <th class="p-2">Tên SP</th><th class="p-2 text-right whitespace-nowrap">SL TP SX (theo LSX)</th>
        <th class="p-2 text-right whitespace-nowrap">SL sử dụng NVL</th>
    </tr></thead><tbody id="${tbodyId}"></tbody>
    <tfoot class="border-t-2 border-slate-300 bg-slate-100 font-semibold">
        <tr><td class="p-2" colspan="3">Tổng</td>
            <td id="${tableId}-production-total" class="p-2 text-right whitespace-nowrap"></td>
            <td id="${tableId}-usage-total" class="p-2 text-right whitespace-nowrap"></td>
        </tr>
    </tfoot>`;
    const tableWrap = document.createElement("div");
    tableWrap.className = "max-h-80 overflow-auto rounded-lg border border-slate-200";
    tableWrap.appendChild(table);
    tableSection.appendChild(search);
    tableSection.appendChild(tableWrap);
    document.getElementById("biUsageDetailHost").appendChild(tableSection);
    const detailButton = document.createElement("button");
    detailButton.type = "button";
    detailButton.className = "mt-4 inline-flex items-center gap-1 text-sm font-semibold text-blue-600 hover:text-blue-800 hover:underline";
    detailButton.innerHTML = '<i class="fa-solid fa-arrow-up-right-from-square" aria-hidden="true"></i><span>Xem chi tiết</span>';
    detailButton.addEventListener("click", () => biOpenUsageDetail(tableSection, widget.title, detailButton, {
        tableId, fallbackUnit, formatQuantity
    }));
    content.appendChild(detailButton);
    dtInit(tableId, {
        tbody: tbodyId,
        cols: [
            row => row.period,
            row => row.ptn,
            row => row.name,
            row => row.productionQuantity,
            row => row.usageQuantity
        ],
        defaultSort: (a, b) => b.period.localeCompare(a.period, "vi", { numeric: true }) ||
            b.usageQuantity - a.usageQuantity ||
            a.ptn.localeCompare(b.ptn, "vi", { numeric: true }),
        row: row => `<tr class="border-t">
            <td class="p-2 whitespace-nowrap">${esc(row.period)}</td><td class="p-2 whitespace-nowrap">${esc(row.ptn)}</td>
            <td class="p-2">${esc(row.name || "(Chưa có tên sản phẩm)")}</td>
            <td class="p-2 text-right whitespace-nowrap">${esc(`${formatQuantity(row.productionQuantity)} (${row.productionUnit || "Chưa có ĐVT"})`)}</td>
            <td class="p-2 text-right whitespace-nowrap">${esc(`${formatQuantity(row.usageQuantity)} (${row.usageUnit || fallbackUnit})`)}</td>
        </tr>`
    });
    const updateTotals = totalRows => {
        const sum = field => totalRows.reduce((total, row) => total + (Number.isFinite(Number(row[field])) ? Number(row[field]) : 0), 0);
        const unit = (field, fallback) => {
            const units = [...new Set(totalRows.map(row => String(row[field] || "").trim()).filter(Boolean))];
            return units.length === 1 ? units[0] : units.length ? "Nhiều ĐVT" : fallback;
        };
        document.getElementById(`${tableId}-production-total`).textContent =
            `${formatQuantity(sum("productionQuantity"))} (${unit("productionUnit", "Chưa có ĐVT")})`;
        document.getElementById(`${tableId}-usage-total`).textContent =
            `${formatQuantity(sum("usageQuantity"))} (${unit("usageUnit", fallbackUnit)})`;
    };
    const setRows = visibleRows => {
        updateTotals(visibleRows);
        dtSet(tableId, visibleRows);
    };
    setRows(rows);
    biUsageTableIds.push(tableId);
    search.addEventListener("input", () => {
        const term = searchableText(search.value.trim());
        setRows(term ? rows.filter(row =>
            searchableText([row.period, row.ptn, row.name, row.productionQuantity, row.usageQuantity]
                .join(" ")).includes(term)) : rows);
    });
}

function biDisposeUsageTables() {
    biUsageTableIds.forEach(tableId => dtDestroy(tableId));
    biUsageTableIds = [];
}

function biAverageSalesValue(average) {
    const value = average.average.toLocaleString("vi-VN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    return `${value} (${average.unit})`;
}

function biAverageLabel(average, widget) {
    return widget.measure === "usage" ? `BQ sử dụng: ${biAverageSalesValue(average)}` : `SL BQ BH: ${biAverageSalesValue(average)}`;
}

function biOutstandingPurchaseSummary(result, widget) {
    const empty = { quantity: 0, unit: "Chưa có ĐVT", periods: new Map() };
    if (widget.measure !== "usage" || !Array.isArray(biOutstandingPurchaseRows)) return empty;
    const periods = new Map();
    const units = new Set();
    let quantity = 0;
    biOutstandingPurchaseRows.forEach(row => {
        if (!biUsageMaterialMatches(row, widget.filter)) return;
        const value = Number(row.sl_da_dat_hang_chua_ve_kho);
        if (!Number.isFinite(value)) return;
        quantity += value;
        const period = widget.timeGrain ? biPeriod(row, widget.timeGrain, "ngay_dk_ve") : "";
        if (period) periods.set(period, (periods.get(period) || 0) + value);
        const unit = String(row.dvt || "").trim();
        if (unit) units.add(unit);
    });
    return {
        quantity,
        unit: units.size === 1 ? [...units][0] : units.size ? "Nhiều ĐVT" : "Chưa có ĐVT",
        periods
    };
}

function biPurchaseProposalSummary(result, widget) {
    const empty = { quantity: 0, unit: "Chưa có ĐVT", periods: new Map() };
    if (widget.measure !== "usage" || biPurchaseProposalAvailable !== true ||
        !Array.isArray(biPurchaseProposalRows)) return empty;
    const selectedRows = biPurchaseProposalRows.filter(row => biUsageMaterialMatches(row, widget.filter));
    const periods = new Map();
    const units = new Set();
    let quantity = 0;
    selectedRows.forEach(row => {
        const value = Number(row.sl_de_xuat_cl);
        const period = widget.timeGrain ? biPeriod(row, widget.timeGrain, "ngay_ct") : "";
        if (!Number.isFinite(value)) return;
        quantity += value;
        if (period) periods.set(period, (periods.get(period) || 0) + value);
        const unit = String(row.dvt || "").trim();
        if (unit) units.add(unit);
    });
    return {
        quantity,
        unit: units.size === 1 ? [...units][0] : units.size ? "Nhiều ĐVT" : "Chưa có ĐVT",
        periods
    };
}

function biOrderSummary(result, widget) {
    const empty = { quantity: 0, unit: "Chưa có ĐVT", periods: new Map() };
    if (widget.measure !== "quantity" || !widget.timeGrain || !result.length) return empty;
    const visibleDimensions = new Set(result.map(group => String(group.key)));
    const visibleSkus = new Set();
    biRows.forEach(row => {
        if (row.__salesReturn) return;
        const [key, label, code = ""] = biDimension(row, widget.dimension);
        if (!visibleDimensions.has(String(key))) return;
        if (widget.filter && !searchableText(`${label} ${key} ${code}`).includes(searchableText(widget.filter))) return;
        visibleSkus.add(String(row.ma_vt || "").trim());
    });
    const bySku = widget.stockBy === "sku";
    let quantity = 0;
    const units = new Set();
    const periods = new Map();
    biOrderRows.forEach(row => {
        if (Number(row.trang_thai_duyet) !== 1) return;
        const [key, label, code = ""] = biDimension(row, widget.dimension);
        if (!visibleDimensions.has(String(key))) return;
        if (widget.filter && !searchableText(`${label} ${key} ${code}`).includes(searchableText(widget.filter))) return;
        if (bySku && !visibleSkus.has(String(row.ma_vt || "").trim())) return;
        if (!bySku && !visibleDimensions.has(String(row.ma_ptn || ""))) return;
        const orderedQuantity = Number(row.so_luong);
        const cancelledQuantity = Number(row.sl_huy || 0);
        if (!Number.isFinite(orderedQuantity) || !Number.isFinite(cancelledQuantity)) return;
        const value = orderedQuantity - cancelledQuantity;
        quantity += value;
        const period = biPeriod(row, widget.timeGrain, "ngay_giao_hang");
        if (period) periods.set(period, (periods.get(period) || 0) + value);
        const unit = String(row.dvt || "").trim();
        if (unit) units.add(unit);
    });
    return {
        quantity,
        unit: units.size === 1 ? [...units][0] : units.size ? "Nhiều ĐVT" : "Chưa có ĐVT",
        periods
    };
}

function biOrderValue(orders) {
    const value = orders.quantity.toLocaleString("vi-VN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    return `${value} (${orders.unit})`;
}

function biOrderLabel(orders) {
    return `SL ĐH: ${biOrderValue(orders)}`;
}

function biOrderTrendLabel(orders, grain) {
    return `SL ĐH theo ${biTimeGrains[grain]} (Tổng: ${biOrderValue(orders)})`;
}

function biOrderPeriodLabel(orders, period) {
    const value = (orders.periods.get(period) || 0).toLocaleString("vi-VN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    return `SL ĐH ${period}: ${value} (${orders.unit}); ${biOrderLabel(orders)}`;
}

function biRenderStackBreakdown(content, result, widget, periods = null, production = null, stockTotals = [], totalUsage = null) {
    const stackDimension = biStackableDimensions.includes(widget.dimension) &&
        widget.chart === "stack" && widget.stackDimension;
    if (!stackDimension) return false;

    const colors = ["#2563eb", "#dc2626", "#059669", "#9333ea", "#d97706", "#0891b2", "#db2777", "#4d7c0f"];
    const hasProductionTotal = Boolean(periods && widget.measure === "quantity");
    const average = biAverageSalesSummary(result, widget, totalUsage);
    const orders = biOrderSummary(result, widget);
    const hasAverage = widget.measure === "quantity" &&
        (average.average !== 0 || average.unit !== "Chưa có ĐVT");
    const movingAverageMap = new Map();
    if (periods) {
        periods.forEach(period => {
            let total = 0;
            result.forEach(group => {
                const cell = group.periods.get(period);
                if (cell) total += Number(cell.value || 0);
            });
            movingAverageMap.set(period, total);
        });
    }
    const movingAverageData = periods ? biMovingAverageSeries(periods, movingAverageMap) : [];
    const hasMovingAverage = periods && ["quantity", "usage"].includes(widget.measure) &&
        (movingAverageData.some(value => value !== 0) || movingAverageData.length);
    const chartStockTotals = widget.measure === "usage" ? [] : stockTotals;
    const series = new Map();
    result.forEach(group => group.breakdowns.forEach(breakdown => {
        const key = periods ? JSON.stringify([group.key, breakdown.key]) : breakdown.key;
        if (!series.has(key)) series.set(key, { key, group, breakdown });
    }));
    const allSeries = [...series.values()];
    const labels = periods || result.map(group => group.label);
    for (let offset = 0; offset < labels.length; offset += periods ? 60 : 100) {
        const part = labels.slice(offset, offset + (periods ? 60 : 100));
        const partGroups = periods ? null : result.slice(offset, offset + 100);
        const wrap = document.createElement("div");
        wrap.className = "relative w-full";
        wrap.style.height = `${Math.max(288, !periods && widget.chart === "bar" ? part.length * 38 : 288)}px`;
        const canvas = document.createElement("canvas");
        canvas.setAttribute("role", "img");
        canvas.setAttribute("aria-label", widget.title);
        wrap.appendChild(canvas);
        content.appendChild(wrap);
        const datasets = allSeries.map((item, index) => {
            const { group, breakdown } = item;
            const data = periods
                ? part.map(period => {
                    const cell = group.periods.get(period);
                    return cell && cell.breakdowns.has(breakdown.key) ? cell.breakdowns.get(breakdown.key).value : 0;
                })
                : partGroups.map(current => {
                    const cell = current.breakdowns.get(breakdown.key);
                    return cell ? cell.value : 0;
                });
            let label = periods ? `${group.label} · ${breakdown.label}` : breakdown.label;
            if (["quantity", "usage"].includes(widget.measure)) label += ` (${breakdown.unit})`;
            return {
                label,
                data,
                backgroundColor: colors[index % colors.length],
                borderColor: colors[index % colors.length],
                borderRadius: 4,
                unit: breakdown.unit
            };
        });
        if (hasProductionTotal) datasets.push({
            type: "line", label: biProductionRemainingLabel(production),
            data: part.map(() => production.remaining),
            borderColor: "#059669", backgroundColor: "#059669", borderDash: [5, 3],
            pointRadius: 2, fill: false
        });
        if (hasProductionTotal) datasets.push({
            type: "line", label: biOrderTrendLabel(orders, widget.timeGrain),
            data: part.map(period => orders.periods.get(period) || 0),
            borderColor: "#7c3aed", backgroundColor: "#7c3aed", borderDash: [3, 3],
            pointRadius: 2, fill: false, spanGaps: false
        });
        if (hasAverage) datasets.push({
            type: "line", label: biAverageLabel(average, widget),
            data: part.map(() => average.average),
            borderColor: "#f97316", backgroundColor: "#f97316", borderDash: [4, 3],
            pointRadius: 2, fill: false
        });
        if (hasMovingAverage) datasets.push({
            type: "line", label: biMovingAverageLabel(widget),
            data: part.map((period, index) => movingAverageData[periods.indexOf(period)] || 0),
            borderColor: "#9333ea", backgroundColor: "#9333ea", borderDash: [2, 2],
            pointRadius: 2, fill: false
        });
        chartStockTotals.forEach((stock, index) => datasets.push({
            type: "line", label: biStockLabel(stock), data: part.map(() => stock.value),
            borderColor: ["#dc2626", "#d97706", "#7c3aed", "#0891b2"][index % 4],
            borderDash: [6, 4], pointRadius: 0, fill: false
        }));
        biCharts.push(new Chart(canvas.getContext("2d"), {
            type: "bar",
            data: { labels: part, datasets },
            options: {
                responsive: true, maintainAspectRatio: false,
                ...(periods ? {} : { indexAxis: "x" }),
                scales: {
                    x: { stacked: true, ...(periods ? { title: { display: true, text: biTimeGrains[widget.timeGrain] } } : {}) },
                    y: { stacked: true }
                },
                plugins: { tooltip: { callbacks: { label: item => {
                    if (hasProductionTotal && item.datasetIndex === allSeries.length) {
                        return biProductionRemainingLabel(production);
                    }
                    if (hasProductionTotal && item.datasetIndex === allSeries.length + 1) {
                        return biOrderPeriodLabel(orders, item.label);
                    }
                    const averageIndex = allSeries.length + (hasProductionTotal ? 2 : 0);
                    if (hasAverage && item.datasetIndex === averageIndex) {
                        return biAverageLabel(average, widget);
                    }
                    const movingAverageIndex = averageIndex + (hasAverage ? 1 : 0);
                    if (hasMovingAverage && item.datasetIndex === movingAverageIndex) {
                        return `${biMovingAverageLabel(widget)}: ${item.raw.toLocaleString("vi-VN", { minimumFractionDigits: 2, maximumFractionDigits: 2 })} (${item.dataset.unit || average.unit})`;
                    }
                    const firstStockIndex = movingAverageIndex + (hasMovingAverage ? 1 : 0);
                    if (item.datasetIndex >= firstStockIndex) {
                        return biStockLabel(chartStockTotals[item.datasetIndex - firstStockIndex]);
                    }
                    return `${item.dataset.label}: ${biValue({ value: item.raw, unit: item.dataset.unit }, widget.measure)}`;
                } } } }
            }
        }));
    }
    return true;
}

function biRenderTime(content, result, widget, totalUsage = null) {
    const production = biProductionSummary(result, widget);
    const average = biAverageSalesSummary(result, widget, totalUsage);
    const orders = biOrderSummary(result, widget);
    const purchaseOrders = biOutstandingPurchaseSummary(result, widget);
    const purchaseProposals = biPurchaseProposalSummary(result, widget);
    const hasProductionTotal = widget.measure === "quantity";
    const stacked = widget.chart === "stack";
    const periods = biPeriodsForRange(biBoard.from, biBoard.to, widget.timeGrain);
    const movingAverageMap = new Map();
    periods.forEach(period => {
        let total = 0;
        if (widget.measure === "usage" && totalUsage && totalUsage.periods instanceof Map) {
            total = Number(totalUsage.periods.get(period) || 0);
        } else {
            result.forEach(group => {
                const cell = group.periods.get(period);
                if (cell) total += Number(cell.value || 0);
            });
        }
        movingAverageMap.set(period, total);
    });
    const movingAverageData = biMovingAverageSeries(periods, movingAverageMap);
    const hasMovingAverage = ["quantity", "usage"].includes(widget.measure) &&
        (movingAverageData.some(value => value !== 0) || movingAverageData.length);
    const stockTotals = biStockTotals(widget, result);
    const displayStockTotals = widget.measure === "usage" ? [] : stockTotals;
    if (widget.chart === "table") {
        const table = document.createElement("table");
        table.className = "w-full text-xs text-left";
        const head = document.createElement("thead");
        head.innerHTML = `<tr><th class="p-2">Thời gian</th><th class="p-2">Chiều phân tích</th><th class="p-2 text-right">Giá trị</th>${displayStockTotals.map(stock => `<th class="p-2 text-right whitespace-nowrap">${esc(biStockLabel(stock))}</th>`).join("")}</tr>`;
        table.appendChild(head);
        const body = document.createElement("tbody");
        for (const period of periods) {
            for (const group of result) {
                const cell = group.periods.get(period);
                if (!cell) continue;
                const row = document.createElement("tr");
                row.className = "border-t";
                row.innerHTML = `<td class="p-2 whitespace-nowrap">${esc(period)}</td><td class="p-2">${esc(group.label)}</td><td class="p-2 text-right whitespace-nowrap">${esc(biValue({ value: cell.value, unit: group.unit }, widget.measure))}</td>${displayStockTotals.map(stock => `<td class="p-2 text-right whitespace-nowrap">${esc(`${biStockValue(stock)} ${stock.unit}`)}</td>`).join("")}`;
                body.appendChild(row);
            }
            if (hasProductionTotal) {
                const orderPeriodRow = document.createElement("tr");
                orderPeriodRow.className = "border-t font-semibold text-violet-700";
                const value = (orders.periods.get(period) || 0).toLocaleString("vi-VN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
                orderPeriodRow.innerHTML = `<td class="p-2 whitespace-nowrap">${esc(period)}</td><td class="p-2">SL ĐH theo kỳ (đã duyệt)</td><td class="p-2 text-right whitespace-nowrap">${esc(`${value} (${orders.unit})`)}</td>${stockTotals.map(() => "<td></td>").join("")}`;
                body.appendChild(orderPeriodRow);
            }
        }
        if (hasProductionTotal) {
            const row = document.createElement("tr");
            row.className = "border-t font-semibold text-emerald-700";
            row.innerHTML = `<td class="p-2 whitespace-nowrap">Tổng kỳ</td><td class="p-2">SL SX còn lại</td><td class="p-2 text-right whitespace-nowrap">${esc(biProductionRemainingValue(production))}</td>${stockTotals.map(() => "<td></td>").join("")}`;
            body.appendChild(row);
            const orderRow = document.createElement("tr");
            orderRow.className = "border-t font-semibold text-violet-700";
            orderRow.innerHTML = `<td class="p-2 whitespace-nowrap">${esc(biBoard.from)} - ${esc(biBoard.to)}</td><td class="p-2">SL ĐH tổng (đã duyệt)</td><td class="p-2 text-right whitespace-nowrap">${esc(biOrderValue(orders))}</td>${stockTotals.map(() => "<td></td>").join("")}`;
            body.appendChild(orderRow);
        }
        if (widget.measure === "quantity" && (average.average !== 0 || average.unit !== "Chưa có ĐVT")) {
            const row = document.createElement("tr");
            row.className = "border-t font-semibold text-orange-700";
            row.innerHTML = `<td class="p-2 whitespace-nowrap">${esc(biBoard.from)} - ${esc(biBoard.to)}</td><td class="p-2">${esc(biAverageLabel(average, widget))}</td><td class="p-2 text-right whitespace-nowrap">${esc(biAverageSalesValue(average))}</td>${stockTotals.map(() => "<td></td>").join("")}`;
            body.appendChild(row);
        }
        if (hasMovingAverage) {
            const latest = movingAverageData[movingAverageData.length - 1] || 0;
            const row = document.createElement("tr");
            row.className = "border-t font-semibold text-purple-700";
            row.innerHTML = `<td class="p-2 whitespace-nowrap">${esc(biBoard.from)} - ${esc(biBoard.to)}</td><td class="p-2">${esc(biMovingAverageLabel(widget))}</td><td class="p-2 text-right whitespace-nowrap">${esc(`${latest.toLocaleString("vi-VN", { minimumFractionDigits: 2, maximumFractionDigits: 2 })} (${average.unit})`)}</td>${stockTotals.map(() => "<td></td>").join("")}`;
            body.appendChild(row);
        }
        table.appendChild(body);
        content.appendChild(table);
        return;
    }
    if (biRenderStackBreakdown(content, result, widget, periods, production, stockTotals, totalUsage)) {
        return;
    }
    const colors = ["#2563eb", "#dc2626", "#059669", "#9333ea", "#d97706", "#0891b2", "#db2777", "#4d7c0f"];
    for (let groupOffset = 0; groupOffset < result.length; groupOffset += 30) {
        const groups = result.slice(groupOffset, groupOffset + 30);
        for (let offset = 0; offset < periods.length; offset += 60) {
            const part = periods.slice(offset, offset + 60);
            const wrap = document.createElement("div");
            wrap.className = "relative w-full h-72";
            const canvas = document.createElement("canvas");
            canvas.setAttribute("role", "img");
            canvas.setAttribute("aria-label", widget.title);
            wrap.appendChild(canvas);
            content.appendChild(wrap);
            biCharts.push(new Chart(canvas.getContext("2d"), {
                type: stacked ? "bar" : widget.chart,
                data: { labels: part, datasets: [
                    ...groups.map((group, i) => ({
                        label: ["quantity", "usage"].includes(widget.measure) ? `${group.label} (${group.unit})` : group.label,
                        data: part.map(period => group.periods.has(period) ? group.periods.get(period).value : null),
                        backgroundColor: colors[i % colors.length], borderColor: colors[i % colors.length], borderRadius: 4
                    })),
                    ...(hasProductionTotal ? [
                        {
                            type: "line", label: biProductionRemainingLabel(production),
                            data: part.map(() => production.remaining),
                            borderColor: "#059669", backgroundColor: "#059669", borderDash: [5, 3],
                            pointRadius: 2, fill: false
                        },
                        {
                            type: "line", label: biOrderTrendLabel(orders, widget.timeGrain),
                            data: part.map(period => orders.periods.get(period) || 0),
                            borderColor: "#7c3aed", backgroundColor: "#7c3aed", borderDash: [3, 3],
                            pointRadius: 2, fill: false, spanGaps: false
                        }
                    ] : []),
                    ...(widget.measure === "quantity" ? [
                        {
                            type: "line", label: biAverageLabel(average, widget),
                            data: part.map(() => average.average),
                            borderColor: "#f97316", backgroundColor: "#f97316", borderDash: [4, 3],
                            pointRadius: 2, fill: false
                        }
                    ] : []),
                    ...(hasMovingAverage ? [
                        {
                            type: "line", label: biMovingAverageLabel(widget),
                            data: part.map(period => movingAverageMap.has(period)
                                ? movingAverageData[periods.indexOf(period)] || 0
                                : 0),
                            borderColor: "#9333ea", backgroundColor: "#9333ea", borderDash: [2, 2],
                            pointRadius: 2, fill: false
                        }
                    ] : []),
                    ...displayStockTotals.map((stock, i) => ({
                        type: "line", label: biStockLabel(stock), data: part.map(() => stock.value),
                        borderColor: ["#dc2626", "#d97706", "#7c3aed", "#0891b2"][i % 4],
                        borderDash: [6, 4], pointRadius: 0, fill: false
                    }))
                ] },
                options: { responsive: true, maintainAspectRatio: false, spanGaps: false,
                    scales: {
                        x: { ...(stacked ? { stacked: true } : {}), title: { display: true, text: biTimeGrains[widget.timeGrain] } },
                        ...(stacked ? { y: { stacked: true } } : {})
                    },
                    plugins: { tooltip: { callbacks: { label: item => {
                        if (hasProductionTotal && item.datasetIndex === groups.length) return biProductionRemainingLabel(production);
                        if (hasProductionTotal && item.datasetIndex === groups.length + 1) return biOrderPeriodLabel(orders, item.label);
                        const averageIndex = groups.length + (hasProductionTotal ? 2 : 0);
                        if (widget.measure === "quantity" && item.datasetIndex === averageIndex) return biAverageLabel(average, widget);
                        const movingAverageIndex = averageIndex + (widget.measure === "quantity" ? 1 : 0);
                        if (hasMovingAverage && item.datasetIndex === movingAverageIndex) {
                            return `${biMovingAverageLabel(widget)}: ${item.raw.toLocaleString("vi-VN", { minimumFractionDigits: 2, maximumFractionDigits: 2 })} (${average.unit})`;
                        }
                        const firstStockIndex = movingAverageIndex + (hasMovingAverage ? 1 : 0);
                        if (item.datasetIndex >= firstStockIndex) {
                            const stock = displayStockTotals[item.datasetIndex - firstStockIndex];
                            return biStockLabel(stock);
                        }
                        const group = groups[item.datasetIndex];
                        return `${group.label}: ${biValue({ value: item.raw, unit: group.unit }, widget.measure)}`;
                    } } } } }
            }));
        }
    }
}

function biValue(group, measure) {
    if (measure === "revenue") return formatVND(group.value);
    const value = group.value.toLocaleString("vi-VN", { maximumFractionDigits: 3 });
    return ["quantity", "usage"].includes(measure) ? `${value} ${group.unit}` : value;
}

function biStockLabel(stock) {
    const value = biStockValue(stock);
    return `Tồn kho: ${value} (${stock.unit})`;
}

function biStockValue(stock) {
    return stock.value.toLocaleString("vi-VN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function biStockTotals(widget, visibleGroups = null) {
    if ((!widget.stockBy && widget.measure !== "usage") || biStockRows === null) return [];
    const bySku = widget.measure === "usage" || widget.stockBy === "sku";
    const field = bySku ? "ma_vt" : "ma_ptn";
    const codes = new Set();
    if (widget.measure === "usage") {
        const sku = String(widget.filter || "").trim();
        if (sku) codes.add(sku);
    } else {
        const filter = searchableText(widget.filter);
        const dimensions = visibleGroups ? new Set(visibleGroups.map(group => String(group.key))) : null;
        biRows.forEach(row => {
            if (row.__salesReturn && widget.measure === "quantity") return;
            const [key, label, code = ""] = biDimension(row, widget.dimension);
            if (dimensions && !dimensions.has(String(key))) return;
            if (filter && !searchableText(`${label} ${key} ${code}`).includes(filter)) return;
            const stockCode = String((bySku ? row.ma_vt : biDimension(row, "ptn")[0]) || "").trim();
            if (stockCode) codes.add(stockCode);
        });
    }
    const totals = new Map();
    biStockRows.forEach(row => {
        if (bySku && !row.ma_vt) return;
        if (!bySku && row.ma_vt && biStockAggregatedPtnCodes.has(row.ma_ptn)) return;
        if (!codes.has(String(row[field] || "").trim())) return;
        const unit = String(row.dvt || "").trim() || "Chưa có ĐVT";
        totals.set(unit, (totals.get(unit) || 0) + row.ton_cuoi);
    });
    return [...totals.entries()].map(([unit, value]) => ({ unit, value })).sort((a, b) => a.unit.localeCompare(b.unit, "vi"));
}

function biStockStatus(widget) {
    if (!widget.stockBy && widget.measure !== "usage") return "";
    if (biStockError) {
        return `<p class="text-xs text-red-700 mt-1">Không tải được dữ liệu tồn kho: ${esc(biStockError)}</p>`;
    }
    if (biStockRows === null) {
        return '<p class="text-xs text-slate-500 mt-1">Đang tải dữ liệu tồn kho...</p>';
    }
    if (!biStockTotals(widget).length) {
        return `<p class="text-xs text-amber-700 mt-1">Không có tồn kho theo ${widget.measure === "usage" || widget.stockBy === "sku" ? "SKU" : "Mã PTN"} khớp với bộ lọc.</p>`;
    }
    return "";
}

function biPurchaseProposalStatus(widget) {
    if (widget.measure !== "usage" || biPurchaseProposalAvailable !== false) return "";
    return '<p class="text-xs text-amber-700 mt-1">Đề xuất mua chỉ hiển thị cho bộ phận CUSX/KHSX; tài khoản hiện tại không thuộc hai bộ phận này.</p>';
}

function biRender() {
    const nextCodeRegistry = biBuildWidgetCodeRegistry();
    const previousSupplyCodeKey = JSON.stringify([...biWidgetCodeRegistry.supplySku].sort());
    const nextSupplyCodeKey = JSON.stringify([...nextCodeRegistry.supplySku].sort());
    if (previousSupplyCodeKey !== nextSupplyCodeKey) {
        biSupplyLoadedCodeKey = null;
        biPurchaseProposalAvailable = null;
        biPurchaseProposalRows = null;
        biOutstandingPurchaseRows = null;
        biSupplyError = "";
    }
    biWidgetCodeRegistry = nextCodeRegistry;
    biCloseUsageDetail();
    biDisposeUsageTables();
    biCharts.forEach(chart => chart.destroy());
    biCharts = [];
    const container = document.getElementById("biWidgets");
    const currentSupplyCodeKey = JSON.stringify([...biWidgetCodeRegistry.supplySku].sort());
    container.innerHTML = "";
    document.getElementById("biEmpty").classList.toggle("hidden", biBoard.widgets.length > 0);
    biBoard.widgets.forEach((widget, index) => {
        const card = document.createElement("section");
        card.className = "min-w-0 bg-white rounded-2xl border border-slate-200 p-4";
        card.innerHTML = `<div class="flex flex-wrap justify-between gap-2"><h3 class="font-bold text-sm">${esc(widget.title)}</h3>
            <div class="flex gap-2 text-xs"><button type="button" data-bi-action="move-up" data-index="${index}" aria-label="Di chuyển lên" title="Di chuyển lên" class="text-slate-500 hover:text-blue-600 disabled:opacity-30" ${index === 0 ? "disabled" : ""}><i class="fa-solid fa-arrow-up"></i></button>
            <button type="button" data-bi-action="move-down" data-index="${index}" aria-label="Di chuyển xuống" title="Di chuyển xuống" class="text-slate-500 hover:text-blue-600 disabled:opacity-30" ${index === biBoard.widgets.length - 1 ? "disabled" : ""}><i class="fa-solid fa-arrow-down"></i></button>
            <button type="button" data-bi-action="edit" data-index="${index}" class="text-blue-600">Sửa</button>
            <button data-bi-action="delete" data-index="${index}" class="text-red-600">Xóa</button></div></div>
            ${biStockStatus(widget)}
            ${biPurchaseProposalStatus(widget)}
            <p class="bi-invalid-status text-xs text-amber-700 mt-1"></p>
            <div class="bi-content mt-3 min-w-0 overflow-auto ${widget.measure === "usage" ? "max-h-[640px]" : "max-h-[360px]"}"></div>`;
        container.appendChild(card);
        const content = card.querySelector(".bi-content");
        if (widget.measure === "usage" &&
            (biUsageRows === null || biSupplyLoadedCodeKey !== currentSupplyCodeKey)) {
            content.textContent = biSupplyError
                ? `Không tải được dữ liệu cung ứng: ${biSupplyError}`
                : "Đang tải lịch sử sử dụng, đơn hàng mua còn lại và đề xuất mua...";
            return;
        }
        if (widget.measure === "usage" && !String(widget.filter || "").trim()) {
            content.textContent = "Hãy sửa widget và chọn một mã vật tư để xem biểu đồ cung ứng và danh sách PTN.";
            return;
        }
        const { result, invalid, totalUsage, usageByPeriod } = biAggregate(widget.measure === "usage" ? biUsageRows : biRows, widget);
        const invalidStatus = card.querySelector(".bi-invalid-status");
        if (invalidStatus) invalidStatus.textContent = invalid ? `Bỏ qua ${invalid} dòng thiếu hoặc sai chỉ tiêu.` : "";
        if (widget.measure === "usage") {
            biRenderUsageReport(content, widget, result, totalUsage, usageByPeriod, index);
            return;
        }
        if (!result.length) {
            const message = document.createElement("p");
            message.className = "text-xs text-slate-500";
            message.textContent = "Không có dữ liệu bán hàng phù hợp.";
            content.appendChild(message);
            return;
        }
        if (widget.timeGrain) { biRenderTime(content, result, widget, totalUsage); return; }
        const stockTotals = biStockTotals(widget, result);
        if (widget.chart === "table") {
            const table = document.createElement("table");
            table.className = "w-full text-xs text-left";
            table.innerHTML = `<thead><tr><th class="p-2">Chiều phân tích</th><th class="p-2 text-right">Giá trị</th>${stockTotals.map(stock => `<th class="p-2 text-right whitespace-nowrap">${esc(biStockLabel(stock))}</th>`).join("")}</tr></thead><tbody>${result.map(group =>
                `<tr class="border-t"><td class="p-2">${esc(group.label)}</td><td class="p-2 text-right whitespace-nowrap">${esc(biValue(group, widget.measure))}</td>${stockTotals.map(stock => `<td class="p-2 text-right whitespace-nowrap">${esc(`${biStockValue(stock)} ${stock.unit}`)}</td>`).join("")}</tr>`).join("")}</tbody>`;
            content.appendChild(table);
            return;
        }
        if (biRenderStackBreakdown(content, result, widget, null, null, stockTotals, totalUsage)) {
            return;
        }
        const stacked = widget.chart === "stack";
        const chartType = stacked ? "bar" : widget.chart;
        for (let offset = 0; offset < result.length; offset += 100) {
            const part = result.slice(offset, offset + 100);
            const wrap = document.createElement("div");
            wrap.className = "relative w-full";
            wrap.style.height = `${Math.max(288, widget.chart === "bar" ? part.length * 38 : 288)}px`;
            const canvas = document.createElement("canvas");
            canvas.setAttribute("role", "img");
            canvas.setAttribute("aria-label", widget.title);
            wrap.appendChild(canvas);
            content.appendChild(wrap);
            const chartStockTotals = widget.measure === "usage" ? [] : stockTotals;
            biCharts.push(new Chart(canvas.getContext("2d"), {
                type: chartType,
                data: { labels: part.map(group => group.label), datasets: [
                    { label: biMeasures[widget.measure], data: part.map(group => group.value), backgroundColor: "#3b82f6", borderColor: "#2563eb", borderRadius: 4 },
                    ...chartStockTotals.map((stock, i) => ({ type: "line", label: biStockLabel(stock), data: part.map(() => stock.value),
                        borderColor: ["#dc2626", "#d97706", "#7c3aed", "#0891b2"][i % 4], borderDash: [6, 4], pointRadius: 0, fill: false }))
                ] },
                options: { responsive: true, maintainAspectRatio: false,
                    ...(widget.chart === "bar" ? { indexAxis: "y", scales: { y: { ticks: { autoSkip: false } } } }
                        : stacked ? { scales: { x: { stacked: true }, y: { stacked: true } } } : {}),
                    plugins: { tooltip: { callbacks: { label: item => item.datasetIndex === 0
                        ? `${biMeasures[widget.measure]}: ${biValue(part[item.dataIndex], widget.measure)}`
                        : biStockLabel(chartStockTotals[item.datasetIndex - 1]) } } } }
            }));
        }
    });
    if (biBoard.widgets.some(widget => widget.measure === "usage" ||
            widget.measure === "quantity" && widget.stockBy) && !biStockError) biLoadStock();
    if (biBoard.widgets.some(widget => widget.measure === "usage") &&
        biUsageRows === null && !biSupplyPromise && !biSupplyError) biLoadSupplyRows();
}

function biMoveWidget(index, offset) {
    if (!biBoard || biBusy || !Number.isInteger(index) || ![-1, 1].includes(offset)) return;
    const target = index + offset;
    if (index < 0 || index >= biBoard.widgets.length || target < 0 || target >= biBoard.widgets.length) return;
    [biBoard.widgets[index], biBoard.widgets[target]] = [biBoard.widgets[target], biBoard.widgets[index]];
    biDirty = true;
    biRender();
    biSetStatus("Thứ tự widget đã thay đổi; chọn Lưu bảng để lưu lại.");
}

function biOpenEditor(index) {
    if (!biBoard || biBusy) return;
    if (index === null && biBoard.widgets.length >= 30) return biSetStatus("Mỗi bảng tối đa 30 widget.");
    const widget = index === null ? { title: "", measure: "revenue", dimension: "month", chart: "bar", filter: "", limit: 0, stockBy: "", stackDimension: "" } : biBoard.widgets[index];
    biEditing = index;
    document.getElementById("biTitle").value = widget.title;
    document.getElementById("biMeasure").value = widget.measure;
    document.getElementById("biDimension").value = widget.dimension;
    document.getElementById("biChart").value = widget.chart;
    document.getElementById("biStackDimension").value = widget.stackDimension || "";
    document.getElementById("biFilter").value = widget.filter;
    biSyncFilterSearch();
    document.getElementById("biLimit").value = String(widget.limit);
    document.getElementById("biTimeGrain").value = widget.timeGrain || "";
    document.getElementById("biStockSku").checked = widget.stockBy === "sku";
    document.getElementById("biStockPtn").checked = widget.stockBy === "ptn";
    biUpdateDimension();
    biUpdateStackDimension();
    document.getElementById("biEditor").classList.remove("hidden");
    document.getElementById("biTitle").focus();
}

function biUpdateDimension() {
    const quantity = document.getElementById("biMeasure").value === "quantity";
    const usage = document.getElementById("biMeasure").value === "usage";
    const chart = document.getElementById("biChart");
    [...chart.options].forEach(option => { option.disabled = usage && option.value !== "line"; });
    if (usage) chart.value = "line";
    document.getElementById("biStockOptions").classList.toggle("hidden", !quantity && !usage);
    if (!quantity && !usage) {
        document.getElementById("biStockSku").checked = false;
        document.getElementById("biStockPtn").checked = false;
    }
    document.getElementById("biStockSku").checked = usage || document.getElementById("biStockSku").checked;
    document.getElementById("biStockSku").disabled = usage;
    if (usage) document.getElementById("biStockPtn").checked = false;
    document.getElementById("biStockPtn").disabled = usage;
    const dimension = document.getElementById("biDimension");
    [...dimension.options].forEach(option => {
        option.disabled = (quantity || usage) && option.value !== "ptn";
        option.hidden = usage && option.value !== "ptn";
    });
    if (quantity) dimension.value = "ptn";
    if (usage) dimension.value = "ptn";
    document.getElementById("biFilterLabel").textContent = usage
        ? "Chọn mã vật tư (bắt buộc)"
        : "Lọc theo tên/mã chiều phân tích (không bắt buộc)";
    document.getElementById("biFilterSearch").required = usage;
    if (!usage) document.getElementById("biFilterSearch").setCustomValidity("");
    const time = document.getElementById("biTimeGrain");
    time.disabled = dimension.value === "month";
    if (time.disabled) time.value = "";
    biUpdateStackDimension();
    biCloseFilterSearch(false);
    biSyncFilterSearch();
}

function biUpdateStackDimension() {
    const field = document.getElementById("biStackDimensionField");
    const select = document.getElementById("biStackDimension");
    const dimension = document.getElementById("biDimension").value;
    const usage = document.getElementById("biMeasure").value === "usage";
    const visible = biStackableDimensions.includes(dimension) &&
        document.getElementById("biChart").value === "stack";
    field.classList.toggle("hidden", !visible);
    [...select.options].forEach(option => { option.disabled = (usage || dimension === "material") && option.value === "business"; });
    if ((usage || dimension === "material") && !["category", "category1"].includes(select.value)) select.value = "category";
    if (visible && !select.value) select.value = "category";
}

function biMaterialFilterOptions() {
    const dimension = document.getElementById("biDimension").value;
    const usage = document.getElementById("biMeasure").value === "usage";
    const cacheKey = usage ? "usage-material" : dimension;
    if (Object.hasOwn(biMaterialFilterOptionCache, cacheKey)) return biMaterialFilterOptionCache[cacheKey];
    const options = new Map();
    if (usage || dimension === "ptn" || dimension === "material") {
        const codes = Object.keys(biMaterials);
        (usage || dimension === "material" ? codes : codes.map(code => ptnOf({ ma_vt: code })).filter(Boolean)).forEach(code => {
            const material = biMaterials[code];
            const name = material && String(material.ten_vt || "").trim();
            options.set(code, { value: code, label: `${name || "Không tìm thấy tên trong danh mục"} — ${code}` });
        });
    } else {
        const codeField = dimension === "category" ? "ma_nhvt" : "ma_nhvt1";
        const nameField = dimension === "category" ? "ten_nhvt" : "ten_nhvt1";
        Object.values(biMaterials).forEach(material => {
            if (!material || typeof material !== "object") return;
            const code = String(material[codeField] || "").trim();
            if (!code) return;
            const name = String(material[nameField] || "").trim();
            options.set(code, { value: code, label: `${name || code} — ${code}` });
        });
    }
    biMaterialFilterOptionCache[cacheKey] = [...options.values()].sort((a, b) => a.label.localeCompare(b.label, "vi", { numeric: true }));
    return biMaterialFilterOptionCache[cacheKey];
}

function biSyncFilterSearch() {
    const value = document.getElementById("biFilter").value;
    const option = document.getElementById("biMeasure").value === "usage" ||
        biMaterialFilterDimensions.includes(document.getElementById("biDimension").value)
        ? biMaterialFilterOptions().find(item => item.value === value)
        : null;
    document.getElementById("biFilterSearch").value = option ? option.label : value;
}

function biCloseFilterSearch(restore = true) {
    const input = document.getElementById("biFilterSearch");
    const menu = document.getElementById("biFilterResults");
    menu.classList.add("hidden");
    biFilterMatches = [];
    biFilterActive = -1;
    input.setAttribute("aria-expanded", "false");
    input.removeAttribute("aria-activedescendant");
    if (restore) biSyncFilterSearch();
}

function biRenderFilterSearch(query) {
    const input = document.getElementById("biFilterSearch");
    const menu = document.getElementById("biFilterResults");
    if (document.getElementById("biMeasure").value !== "usage" &&
        !biMaterialFilterDimensions.includes(document.getElementById("biDimension").value)) {
        biCloseFilterSearch(false);
        return;
    }
    const rect = input.getBoundingClientRect();
    const width = Math.min(Math.max(rect.width, 320), window.innerWidth - 16);
    menu.style.width = `${width}px`;
    menu.style.left = `${Math.max(8, Math.min(rect.left, window.innerWidth - width - 8))}px`;
    menu.style.top = `${Math.min(rect.bottom + 4, window.innerHeight - 80)}px`;
    menu.style.maxHeight = `${Math.max(60, Math.min(280, window.innerHeight - Math.min(rect.bottom + 4, window.innerHeight - 80) - 8))}px`;
    const term = searchableText(query.trim());
    const matches = biMaterialFilterOptions().filter(option => searchableText(option.label).includes(term));
    const displayed = matches.slice(0, 100);
    menu.innerHTML = displayed.map((option, index) =>
        `<div id="biFilterResults-${index}" role="option" aria-selected="${option.value === document.getElementById("biFilter").value}" data-index="${index}" class="px-3 py-2 cursor-pointer hover:bg-blue-50 text-slate-700 break-words">${esc(option.label)}</div>`).join("")
        || '<div class="px-3 py-2 text-slate-500">Không tìm thấy kết quả.</div>';
    if (matches.length > displayed.length) {
        menu.insertAdjacentHTML("beforeend", `<div class="px-3 py-2 text-slate-500">Hiển thị 100 / ${matches.length} kết quả. Nhập thêm để tìm.</div>`);
    }
    biFilterMatches = displayed;
    biFilterActive = -1;
    menu.classList.remove("hidden");
    input.setAttribute("aria-expanded", "true");
}

function biSetFilterSearchActive(index) {
    const input = document.getElementById("biFilterSearch");
    const menu = document.getElementById("biFilterResults");
    const options = [...menu.querySelectorAll("[role='option']")];
    if (index < 0 || index >= options.length) return;
    biFilterActive = index;
    options.forEach((option, optionIndex) => {
        option.classList.toggle("bg-blue-100", optionIndex === index);
    });
    input.setAttribute("aria-activedescendant", options[index].id);
    options[index].scrollIntoView({ block: "nearest" });
}

function biSelectFilterSearchOption(option) {
    document.getElementById("biFilter").value = option.value;
    document.getElementById("biFilterSearch").value = option.label;
    document.getElementById("biFilterSearch").setCustomValidity("");
    biCloseFilterSearch(false);
}

document.getElementById("biMeasure").addEventListener("change", biUpdateDimension);
document.getElementById("biDimension").addEventListener("change", biUpdateDimension);
document.getElementById("biChart").addEventListener("change", biUpdateStackDimension);
document.getElementById("biFilterSearch").addEventListener("focus", event => biRenderFilterSearch(event.target.value));
document.getElementById("biFilterSearch").addEventListener("input", event => {
    document.getElementById("biFilter").value = event.target.value.trim();
    event.target.setCustomValidity("");
    biRenderFilterSearch(event.target.value);
});
document.getElementById("biFilterSearch").addEventListener("keydown", event => {
    const menu = document.getElementById("biFilterResults");
    if (event.key === "Escape") {
        biCloseFilterSearch();
    } else if (event.key === "ArrowDown" || event.key === "ArrowUp") {
        if (menu.classList.contains("hidden")) biRenderFilterSearch(event.target.value);
        if (!biFilterMatches.length) return;
        event.preventDefault();
        const next = event.key === "ArrowDown"
            ? (biFilterActive + 1) % biFilterMatches.length
            : biFilterActive <= 0 ? biFilterMatches.length - 1 : biFilterActive - 1;
        biSetFilterSearchActive(next);
    } else if (event.key === "Enter" && !menu.classList.contains("hidden") && biFilterMatches.length) {
        event.preventDefault();
        const index = biFilterActive >= 0 ? biFilterActive : 0;
        biSelectFilterSearchOption(biFilterMatches[index]);
    }
});
document.getElementById("biFilterClear").addEventListener("click", () => {
    document.getElementById("biFilter").value = "";
    document.getElementById("biFilterSearch").value = "";
    biCloseFilterSearch(false);
    document.getElementById("biFilterSearch").focus();
});
document.getElementById("biFilterResults").addEventListener("mousedown", event => {
    if (event.target.closest("[role='option']")) event.preventDefault();
});
document.getElementById("biFilterResults").addEventListener("click", event => {
    const option = event.target.closest("[role='option']");
    if (!option) return;
    const selected = biFilterMatches[Number(option.dataset.index)];
    if (selected) biSelectFilterSearchOption(selected);
});
document.body.appendChild(document.getElementById("biFilterResults"));
document.addEventListener("click", event => {
    if (event.target.closest("#biFilterSearch, #biFilterResults")) return;
    if (document.getElementById("biFilterResults").classList.contains("hidden")) return;
    biCloseFilterSearch();
});
document.getElementById("biStockSku").addEventListener("change", event => {
    if (event.target.checked) document.getElementById("biStockPtn").checked = false;
});
document.getElementById("biStockPtn").addEventListener("change", event => {
    if (event.target.checked) document.getElementById("biStockSku").checked = false;
});
document.getElementById("biAdd").addEventListener("click", () => biOpenEditor(null));
document.getElementById("biCancel").addEventListener("click", () => {
    biCloseFilterSearch();
    document.getElementById("biEditor").classList.add("hidden");
});
document.getElementById("biReload").addEventListener("click", biLoadBoard);
document.getElementById("biSave").addEventListener("click", biSaveBoard);
document.getElementById("biApply").addEventListener("click", biApplyDates);
document.getElementById("biDaysAhead").addEventListener("input", event => {
    try {
        const days = biReadDaysAhead();
        document.getElementById("biTo").value = biDateAfterDays(days);
        if (biBoard && !biBoard.autoTo) {
            biDirty = true;
            biBoard.autoTo = true;
        }
    } catch (error) {
        document.getElementById("biTo").value = "";
    }
});
document.getElementById("biRefreshData").addEventListener("click", biRefreshData);
document.getElementById("biEditorForm").addEventListener("submit", event => {
    event.preventDefault();
    const title = document.getElementById("biTitle").value.trim();
    if (!title) { document.getElementById("biTitle").setCustomValidity("Vui lòng nhập tên widget."); document.getElementById("biTitle").reportValidity(); return; }
    document.getElementById("biTitle").setCustomValidity("");
    const measure = document.getElementById("biMeasure").value;
    const filter = document.getElementById("biFilter").value.trim();
    if (measure === "usage" && !biMaterialFilterOptions().some(option => option.value === filter)) {
        const filterInput = document.getElementById("biFilterSearch");
        filterInput.setCustomValidity("Chọn một mã vật tư từ danh sách để xem báo cáo theo PTN.");
        filterInput.reportValidity();
        return;
    }
    document.getElementById("biFilterSearch").setCustomValidity("");
    const widget = {
        id: biEditing === null ? crypto.randomUUID() : biBoard.widgets[biEditing].id,
        title, measure, dimension: document.getElementById("biDimension").value,
        chart: document.getElementById("biChart").value, filter, limit: Number(document.getElementById("biLimit").value),
        stackDimension: biStackableDimensions.includes(document.getElementById("biDimension").value) && document.getElementById("biChart").value === "stack"
            ? document.getElementById("biStackDimension").value : "",
        timeGrain: document.getElementById("biTimeGrain").value,
        stockBy: document.getElementById("biStockSku").checked ? "sku" : document.getElementById("biStockPtn").checked ? "ptn" : ""
    };
    if (biEditing === null) biBoard.widgets.push(widget); else biBoard.widgets[biEditing] = widget;
    biDirty = true;
    biCloseFilterSearch();
    document.getElementById("biEditor").classList.add("hidden");
    biRender();
    biSetStatus("Widget đã cập nhật; hãy chọn Lưu bảng để lưu thay đổi.");
});
document.getElementById("biTitle").addEventListener("input", event => event.target.setCustomValidity(""));
document.getElementById("biWidgets").addEventListener("click", event => {
    const button = event.target.closest("[data-bi-action]");
    if (!button || biBusy) return;
    const index = Number(button.dataset.index);
    if (button.dataset.biAction === "edit") return biOpenEditor(index);
    if (button.dataset.biAction === "move-up") return biMoveWidget(index, -1);
    if (button.dataset.biAction === "move-down") return biMoveWidget(index, 1);
    if (button.dataset.biAction !== "delete") return;
    if (!confirm("Xóa widget này khỏi bảng?")) return;
    biBoard.widgets.splice(index, 1);
    biDirty = true;
    biRender();
    biSetStatus("Widget đã xóa; hãy chọn Lưu bảng để lưu thay đổi.");
});
