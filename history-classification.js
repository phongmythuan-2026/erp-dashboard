(function (root, factory) {
    const api = factory();
    root.ERPHistoryClassification = api;
    if (typeof module === "object" && module.exports) module.exports = api;
})(globalThis, function () {
    function classifyHistoryRows(rows, periods, accessors) {
        if (!Array.isArray(rows) || !Array.isArray(periods) || periods.length !== 12 ||
            new Set(periods).size !== 12) {
            throw new Error("Phân loại lịch sử cần đúng 12 tháng khác nhau.");
        }
        if (!accessors || ["abcKeyOf", "abcGroupOf", "abcValueOf", "xyzKeyOf", "xyzValueOf"]
            .some(name => typeof accessors[name] !== "function")) {
            throw new Error("Cấu hình phân loại lịch sử không hợp lệ.");
        }

        const abcGroups = new Map();
        const xyzValues = new Map();
        rows.forEach((row, index) => {
            const abcKey = String(accessors.abcKeyOf(row));
            const abcGroup = String(accessors.abcGroupOf(row));
            let abcBucket = abcGroups.get(abcGroup);
            if (!abcBucket) {
                abcBucket = new Map();
                abcGroups.set(abcGroup, abcBucket);
            }
            let abcEntry = abcBucket.get(abcKey);
            if (!abcEntry) {
                abcEntry = { value: 0 };
                abcBucket.set(abcKey, abcEntry);
            }
            const abcValue = Number(accessors.abcValueOf(row));
            if (Number.isFinite(abcValue)) abcEntry.value += abcValue;

            const xyzKey = String(accessors.xyzKeyOf(row));
            let monthlyValues = xyzValues.get(xyzKey);
            if (!monthlyValues) {
                monthlyValues = Array(12).fill(0);
                xyzValues.set(xyzKey, monthlyValues);
            }
            periods.forEach((period, periodIndex) => {
                const quantity = Number(accessors.xyzValueOf(row, period));
                if (Number.isFinite(quantity)) monthlyValues[periodIndex] += quantity;
            });
        });

        const abcClasses = new Map();
        abcGroups.forEach((entries, group) => {
            const ranked = [...entries.entries()]
                .map(([key, entry]) => ({ key, value: Math.max(0, entry.value) }))
                .sort((a, b) => b.value - a.value || a.key.localeCompare(b.key, "vi", { numeric: true }));
            const total = ranked.reduce((sum, entry) => sum + entry.value, 0);
            let cumulative = 0;
            ranked.forEach(entry => {
                const shareBefore = total > 0 ? cumulative / total : 1;
                const abc = entry.value <= 0 || total <= 0 ? "C"
                    : shareBefore < 0.8 ? "A"
                        : shareBefore < 0.95 ? "B" : "C";
                abcClasses.set(JSON.stringify([group, entry.key]), abc);
                cumulative += entry.value;
            });
        });

        const xyzClasses = new Map();
        xyzValues.forEach((monthlyValues, key) => {
            const demand = monthlyValues.map(value => Math.max(0, value));
            const total = demand.reduce((sum, value) => sum + value, 0);
            const mean = total / 12;
            const variance = demand.reduce((sum, value) => sum + (value - mean) ** 2, 0) / 12;
            const cv = mean > 0 ? Math.sqrt(variance) / mean : null;
            const activeMonths = demand.filter(value => value > 0).length;
            const xyz = activeMonths >= 9 && cv !== null && cv <= 0.5 ? "X"
                : activeMonths >= 6 && cv !== null && cv <= 1 ? "Y" : "Z";
            xyzClasses.set(key, { xyz, activeMonths, cv });
        });

        return rows.map(row => {
            const abcClassKey = JSON.stringify([
                String(accessors.abcGroupOf(row)),
                String(accessors.abcKeyOf(row))
            ]);
            const abc = abcClasses.get(abcClassKey) || "C";
            const xyz = xyzClasses.get(String(accessors.xyzKeyOf(row))) || { xyz: "Z", activeMonths: 0, cv: null };
            return {
                ...row,
                abc,
                xyz: xyz.xyz,
                abcXyz: `${abc}-${xyz.xyz}`,
                xyzActiveMonths: xyz.activeMonths,
                xyzCv: xyz.cv
            };
        });
    }

    return Object.freeze({ classifyHistoryRows });
});
