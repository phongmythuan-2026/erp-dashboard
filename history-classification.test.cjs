const assert = require("node:assert/strict");
const test = require("node:test");
const { classifyHistoryRows } = require("./history-classification.js");

const periods = Array.from({ length: 12 }, (_, index) => `2026-${String(index + 1).padStart(2, "0")}`);
const accessors = {
    abcKeyOf: row => row.key,
    abcGroupOf: row => row.unit,
    abcValueOf: row => row.value,
    xyzKeyOf: row => row.key,
    xyzValueOf: (row, period) => row[period] || 0
};

test("ABC uses descending cumulative value and assigns zero-value rows to C", () => {
    const rows = [
        { key: "a", unit: "VND", value: 80 },
        { key: "b", unit: "VND", value: 15 },
        { key: "c", unit: "VND", value: 5 },
        { key: "d", unit: "VND", value: 0 }
    ];

    const result = classifyHistoryRows(rows, periods, accessors);

    assert.deepEqual(result.map(row => row.abc), ["A", "B", "C", "C"]);
});

test("ABC ranks usage independently within each unit", () => {
    const rows = [
        { key: "kg-a", unit: "KG", value: 90 },
        { key: "kg-b", unit: "KG", value: 10 },
        { key: "l-a", unit: "L", value: 90 },
        { key: "l-b", unit: "L", value: 10 }
    ];

    const result = classifyHistoryRows(rows, periods, accessors);

    assert.deepEqual(result.map(row => row.abc), ["A", "B", "A", "B"]);
});

test("ABC group identity prevents the same key from overwriting another unit's class", () => {
    const rows = [
        { key: "shared", unit: "KG", value: 90 },
        { key: "kg-other", unit: "KG", value: 10 },
        { key: "shared", unit: "L", value: 10 },
        { key: "l-other", unit: "L", value: 90 }
    ];

    const result = classifyHistoryRows(rows, periods, accessors);

    assert.deepEqual(result.map(row => row.abc), ["A", "B", "B", "A"]);
});

test("XYZ includes inactive months and applies both month-count and CV thresholds", () => {
    const steady = Object.fromEntries(periods.map(period => [period, 10]));
    const sixMonths = Object.fromEntries(periods.map((period, index) => [period, index < 6 ? 10 : 0]));
    const fiveMonths = Object.fromEntries(periods.map((period, index) => [period, index < 5 ? 10 : 0]));
    const rows = [
        { key: "x", unit: "KG", value: 1, ...steady },
        { key: "y", unit: "KG", value: 1, ...sixMonths },
        { key: "z", unit: "KG", value: 1, ...fiveMonths }
    ];

    const result = classifyHistoryRows(rows, periods, accessors);

    assert.deepEqual(result.map(row => [row.xyz, row.xyzActiveMonths]), [["X", 12], ["Y", 6], ["Z", 5]]);
    assert.equal(result[1].xyzCv, 1);
});

test("ABC can aggregate a SKU's revenue across units while XYZ stays unit-specific", () => {
    const rows = [
        { key: "sku-a", unit: "KG", value: 70, ...Object.fromEntries(periods.map(period => [period, 10])) },
        { key: "sku-a", unit: "BOTTLE", value: 20, ...Object.fromEntries(periods.map(period => [period, 1])) },
        { key: "sku-b", unit: "KG", value: 10, ...Object.fromEntries(periods.map(period => [period, 0])) }
    ];
    const salesAccessors = { ...accessors, abcKeyOf: row => row.key, abcGroupOf: () => "VND" };

    const result = classifyHistoryRows(rows, periods, salesAccessors);

    assert.deepEqual(result.map(row => [row.abc, row.xyz]), [["A", "X"], ["A", "X"], ["B", "Z"]]);
});

test("classification rejects a window other than twelve distinct months", () => {
    assert.throws(() => classifyHistoryRows([], periods.slice(1), accessors), /đúng 12 tháng/);
});
