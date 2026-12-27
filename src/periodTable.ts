"use strict";

/**
 * X 軸の種類が「連続」のとき、縦棒の下に置く凡例の表の列。棒の 1 本ずつには値が入らないので、
 *
 * - 日付の軸で、どの行の値も足せる：日・週・月・四半期・年のうち、入るいちばん細かい期間の合計を、その期間の棒の下に置く
 * - 日付の軸の累計：同じ期間ごとに、期間の最後の日の値を置く（累計した値は足さない）
 * - それ以外（率・平均が混ざる、数値の軸）：全体の値と、最新・最大・最小を左から並べる。どれも届いた値で、足して作らない
 */

import { ContinuousAxis } from "./continuousAxis";
import { CELL_PAD, LegendTableModel, linesOf, TableLine, TableMetrics, widestOf } from "./legendTable";
import { measureTextWidth } from "./unitUtils";
import { maxOf } from "./shared/minMax";

/** 表の値の列。中心と幅は、描く範囲の左の端から */
export interface TableColumns {
    heads: string[];
    centers: number[];
    /** 見出しの位置。期間は列の真ん中、まとめの値は値と同じく右 */
    headAnchor: "middle" | "end";
    /** 値の列の幅（値は中心から半分の所で右にそろえる） */
    cellWidth: number;
    textAt: (line: TableLine, column: number) => string;
}

export const PERIOD_UNITS = ["day", "week", "month", "quarter", "year"] as const;
export type PeriodUnit = (typeof PERIOD_UNITS)[number];

export interface Period {
    label: string;
    /** この期間に入るカテゴリの番号（日付の順） */
    indexes: number[];
}

/** 期間の最初の日。週は月曜から */
function startOf(date: Date, unit: PeriodUnit): Date {
    const [y, m, d] = [date.getFullYear(), date.getMonth(), date.getDate()];
    if (unit === "year") return new Date(y, 0, 1);
    if (unit === "quarter") return new Date(y, m - (m % 3), 1);
    if (unit === "month") return new Date(y, m, 1);
    return new Date(y, m, unit === "week" ? d - ((date.getDay() + 6) % 7) : d);
}

function labelOf(start: Date, unit: PeriodUnit, withYear: boolean): string {
    const [y, m, d] = [start.getFullYear(), start.getMonth() + 1, start.getDate()];
    if (unit === "year") return `${y}年`;
    const year = withYear ? `${y}/` : "";
    // 四半期は年度の始まりで番号が変わるので、番号でなく月で書く
    if (unit === "quarter") return withYear ? `${year}${m}〜${m + 2}` : `${m}〜${m + 2}月`;
    if (unit === "month") return withYear ? `${year}${m}` : `${m}月`;
    return `${year}${m}/${d}${unit === "week" ? "〜" : ""}`;
}

/** 日付（ミリ秒）を期間に分ける。値の無い期間は作らない */
export function periodsOf(values: number[], unit: PeriodUnit): Period[] {
    const order = values.map((_, i) => i).sort((a, b) => values[a] - values[b]);
    const starts = new Map<number, number[]>();
    for (const i of order) {
        const start = startOf(new Date(values[i]), unit).getTime();
        const known = starts.get(start);
        if (known) known.push(i);
        else starts.set(start, [i]);
    }
    const years = new Set(values.map((value) => new Date(value).getFullYear()));
    // 週は、データの始まる日より前の日を書かない（1 月 1 日からのデータの最初の週を、前の年の日付にしない）
    const shownOf = (start: number, first: number) => new Date(unit === "week" ? Math.max(start, first) : start);
    return [...starts].map(([start, indexes]) => ({ label: labelOf(shownOf(start, values[indexes[0]]), unit, years.size > 1), indexes }));
}

/**
 * 列の中心を、幅 width の列が重ならず length の中に収まるように寄せる。入らないか、列の幅の半分より離れるなら null
 * （データの始まりと終わりの、日数の少ない期間だけが隣と近い）
 */
export function spreadCenters(wanted: number[], width: number, length: number): number[] | null {
    if (wanted.length * width > length) return null;
    const placed = [...wanted];
    for (let k = 0; k < placed.length; k++) placed[k] = Math.max(placed[k], k ? placed[k - 1] + width : width / 2);
    for (let k = placed.length - 1; k >= 0; k--) placed[k] = Math.min(placed[k], k < placed.length - 1 ? placed[k + 1] - width : length - width / 2);
    return placed.every((x, k) => Math.abs(x - wanted[k]) <= width / 2 + 0.5) ? placed : null;
}

/** 値の書き方のまとまり（桁をそろえる範囲）ごとに、列の値の文字を作る */
function textsOf(lines: TableLine[], valuesOf: (line: TableLine) => Array<number | null>): Map<TableLine, string[]> {
    const values = new Map(lines.map((line) => [line, valuesOf(line)]));
    const scales = new Map<string, Array<number | null>>();
    for (const line of lines) scales.set(line.scale, [...(scales.get(line.scale) ?? []), ...values.get(line)!]);
    return new Map(
        lines.map((line) => {
            const write = line.writerOf(scales.get(line.scale)!);
            return [line, values.get(line)!.map((value) => (value === null ? "" : write(value)))];
        })
    );
}

/** 期間の最後の、空白でない値 */
function lastOf(line: TableLine, indexes: number[]): number | null {
    for (let k = indexes.length - 1; k >= 0; k--) {
        const value = line.valueAt(indexes[k]);
        if (value !== null) return value;
    }
    return null;
}

const allLines = (model: LegendTableModel) => [...linesOf(model), ...(model.total ? [model.total] : [])];
const boldOf = (metrics: TableMetrics) => ({ ...metrics.font, bold: true });

interface PeriodTexts {
    periods: Period[];
    texts: Map<TableLine, string[]>;
    valueWidth: number;
}
/** 期間の値の文字。幅が変わるたびに作り直さない。足せない行があれば null */
const PERIOD_TEXTS = new WeakMap<LegendTableModel, Map<PeriodUnit, PeriodTexts | null>>();
function periodTextsOf(model: LegendTableModel, axis: ContinuousAxis, unit: PeriodUnit, metrics: TableMetrics): PeriodTexts | null {
    const known = PERIOD_TEXTS.get(model) ?? new Map<PeriodUnit, PeriodTexts | null>();
    PERIOD_TEXTS.set(model, known);
    if (known.has(unit)) return known.get(unit)!;
    const lines = allLines(model);
    const wholeYears = periodsOf(axis.values, "year").length > 1;
    const periods = periodsOf(axis.values, unit).map((period): Period => {
        if (!model.cumulative) return period;
        // 累計は「いつの時点の値か」を見出しに書く
        return { ...period, label: labelOf(new Date(axis.values[period.indexes[period.indexes.length - 1]]), "day", wholeYears) };
    });
    const make = (): PeriodTexts => {
        const texts = textsOf(lines, (line) => periods.map(({ indexes }) => (model.cumulative ? lastOf(line, indexes) : line.sumOf!(indexes))));
        return { periods, texts, valueWidth: Math.ceil(widestOf([...texts.values()].flat(), boldOf(metrics))) };
    };
    const made = model.cumulative || lines.every((line) => line.sumOf) ? make() : null;
    known.set(unit, made);
    return made;
}

/** 入るいちばん細かい期間の列。centerOf はカテゴリの番号の棒の中心、length は描く範囲の幅。足せない行があるか、年でも入らなければ null */
export function periodColumnsOf(model: LegendTableModel, axis: ContinuousAxis, metrics: TableMetrics, centerOf: (index: number) => number, length: number): TableColumns | null {
    if (!axis.isDate) return null;
    for (const unit of PERIOD_UNITS) {
        // 期間の数だけで入らないと分かるものは、文字を作らない（数万日ぶんを書かない）
        if (periodsOf(axis.values, unit).length * metrics.font.size > length) continue;
        const made = periodTextsOf(model, axis, unit, metrics);
        if (!made) return null;
        const { periods, texts, valueWidth } = made;
        const width = Math.ceil(Math.max(valueWidth, maxOf(periods.map((period) => measureTextWidth(period.label, boldOf(metrics)))))) + CELL_PAD * 2;
        const centers = spreadCenters(periods.map(({ indexes }) => (centerOf(indexes[0]) + centerOf(indexes[indexes.length - 1])) / 2), width, length);
        if (centers) return { heads: periods.map((period) => period.label), centers, headAnchor: "middle", cellWidth: valueWidth + CELL_PAD * 2, textAt: (line, k) => texts.get(line)?.[k] ?? "" };
    }
    return null;
}

/** 全体・最新・最大・最小の列。左から詰めて並べ、入らなければ後ろの列から外す。全体の列も入らなければ null */
export function summaryColumnsOf(model: LegendTableModel, axis: ContinuousAxis, metrics: TableMetrics, length: number): TableColumns | null {
    const lines = allLines(model);
    const order = axis.values.map((_, i) => i).sort((a, b) => axis.values[a] - axis.values[b]);
    const spansYears = axis.isDate && new Date(axis.min).getFullYear() !== new Date(axis.max).getFullYear();
    const nameOf = (i: number) => (axis.isDate ? labelOf(new Date(axis.values[i]), "day", spansYears) : axis.formatNumber(axis.values[i]));
    const latest = [...order].reverse().find((i) => lines.some((line) => line.valueAt(i) !== null));
    /** 大きい（小さい）値のカテゴリ。同じ値なら先のもの */
    const peakOf = (line: TableLine, sign: 1 | -1): number | undefined => {
        let found: number | undefined;
        for (const i of order) {
            const value = line.valueAt(i);
            if (value !== null && (found === undefined || sign * value > sign * line.valueAt(found)!)) found = i;
        }
        return found;
    };
    const peaks = new Map(lines.map((line) => [line, { max: peakOf(line, 1), min: peakOf(line, -1) }]));
    const texts = textsOf(lines, (line) => {
        const { max, min } = peaks.get(line)!;
        const at = (i: number | undefined) => (i === undefined ? null : line.valueAt(i));
        return [line.whole ?? null, at(latest), at(max), at(min)];
    });
    const withName = (text: string, i: number | undefined) => (text && i !== undefined ? `${text}（${nameOf(i)}）` : text);
    const columns = [
        { head: axis.isDate ? "期間全体" : "全体", textOf: (line: TableLine) => texts.get(line)![0] },
        // 数値の軸の端の値は「最新」ではないので出さない
        ...(axis.isDate && latest !== undefined ? [{ head: `最新（${nameOf(latest)}）`, textOf: (line: TableLine) => texts.get(line)![1] }] : []),
        { head: "最大", textOf: (line: TableLine) => withName(texts.get(line)![2], peaks.get(line)!.max) },
        { head: "最小", textOf: (line: TableLine) => withName(texts.get(line)![3], peaks.get(line)!.min) },
    ];
    const font = boldOf(metrics);
    const widths = columns.map(({ head, textOf }) => Math.ceil(maxOf([measureTextWidth(head, font), widestOf(lines.map(textOf), font)])) + CELL_PAD * 4);
    for (let count = columns.length; count > 0; count--) {
        const width = maxOf(widths.slice(0, count));
        if (width * count > length) continue;
        const shown = columns.slice(0, count);
        return { heads: shown.map((column) => column.head), centers: shown.map((_, k) => width * (k + 0.5)), headAnchor: "end", cellWidth: width, textAt: (line, k) => shown[k].textOf(line) };
    }
    return null;
}
