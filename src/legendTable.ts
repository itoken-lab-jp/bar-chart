"use strict";

/**
 * 凡例の表の行と、置く大きさの計算。描くのは LegendTableView.tsx。
 *
 * - 合計の表：グラフの右に、系列ごとの全体の値と構成比。行は見出しで並べ替える（棒の順と色は変えない）
 * - 項目ごとの表：縦棒はグラフの下に系列を行、横棒はグラフの右に系列を列にして、値を棒の位置にそろえる
 *
 * 比較レイヤーがあれば、系列の無いグラフではレイヤーを 1 行ずつ、系列のあるグラフではレイヤーごとのまとまり（見出しの行と系列の行）にする。
 * 入らない大きさでは null を返し、描く側は標準の凡例に戻す
 */

import { LegendItemInfo, LegendLevel, ViewModel } from "./viewModel";
import { layerOpacity } from "./layout";
import { COMPARE_LAYOUTS, LEGEND_FORMS } from "./settings";
import { shortNamesOf } from "./shortNames";
import { FontSpec, measureTextWidth } from "./unitUtils";
import { legendMarkerGap, legendMarkerRadius, legendRowHeight } from "./shared/legend";
import { graphemesOf } from "./shared/text";
import { maxOf } from "./shared/minMax";

/** 表に書く名前 */
export interface TableName {
    name: string;
    /** 共通の先頭を省いた、比較レイヤーの名前。省けなければ無し */
    short?: string;
}
/** 表に書く方の名前。short は、狭くて比較レイヤーの名前がそのまま入らない表か */
export const shownNameOf = ({ name, short: shortName }: TableName, short: boolean): string => (short && shortName) || name;

/** 表の 1 行（横棒の項目ごとの表では 1 列） */
export interface TableLine extends TableName {
    key: string;
    /** head はまとまりの見出し（比較レイヤーの名前とその合計）、total は系列をまとめた行 */
    kind: "head" | "row" | "total";
    /** 見出しの行の下に続く行か（印と名前を 1 段下げる） */
    indented?: boolean;
    /** 印と選択に使う凡例の項目。印の無い行は無し */
    entry?: LegendItemInfo;
    /** 比較レイヤーの番号（レイヤーが無ければ 0） */
    layer: number;
    /** 全体の値。並べ替えに使う */
    whole: number | null | undefined;
    wholeText: string;
    /** 構成比（0〜1）。出せなければ null */
    share: number | null;
    /** カテゴリの番号（categoryGroups の添字）ごとの値の文字。空白は空 */
    cellAt: (index: number) => string;
    /** カテゴリの番号ごとの値。空白は null */
    valueAt: (index: number) => number | null;
    /** カテゴリをまとめた値。足しても正しい値にならない行（率・平均・累計）は無し */
    sumOf?: (indexes: number[]) => number | null;
    /** 小数の桁をそろえる行のまとまり */
    scale: string;
    /** 一緒に出す値から桁を決めて、値を文字にする */
    writerOf: (values: Array<number | null>) => (value: number) => string;
}

/** 足した値。どれも空白なら空白 */
function sumBy(valueAt: (index: number) => number | null, indexes: number[]): number | null {
    let sum: number | null = null;
    for (const i of indexes) {
        const value = valueAt(i);
        if (value !== null) sum = (sum ?? 0) + value;
    }
    return sum;
}

/** どの比較レイヤーでもないことを示す番号（系列の見出し） */
export const ALL_LAYERS = -1;

/** 並べ替えのまとまり。まとまりをまたいで並べ替えない */
interface TableSection {
    head?: TableLine;
    rows: TableLine[];
}

/** 上の階層の値ごとの合計。1 段ぶん */
export interface LevelTotal {
    key: string;
    name: string;
    runs: LegendLevel["runs"];
    /** 比較レイヤーごと（無ければ 1 つ）の、runs と同じ並びの値と文字 */
    layers: Array<{ values: Array<number | null>; texts: string[] }>;
    /** 線ごとの、runs と同じ並びの文字 */
    lines: Array<{ key: string; name: string; texts: string[] }>;
}

/** 横棒の右の表の、系列 1 つ。比較レイヤーがあれば、レイヤーごとの値を隣に並べる */
export interface SeriesColumns {
    head: TableLine;
    cells: TableLine[];
}

export interface LegendTableModel {
    /** 比較レイヤーの名前の行（印と選択だけに使う）。無ければ空 */
    layers: TableLine[];
    seriesColumns: SeriesColumns[];
    /** 系列をまとめた値。比較レイヤーごと。出さなければ空 */
    totals: TableLine[];
    levels: LevelTotal[];
    /** 横棒の右の表を、比較レイヤーごとにまとめるか（既定は系列ごと） */
    byLayer: boolean;
    /** 2 つの比較レイヤーの差（手前 − 奥）の書き方。差を出さなければ null */
    diffText: ((value: number) => string) | null;
    /** 項目をまとめた全体の値の行（横棒の右の表のいちばん下）の名前。出さなければ null */
    footName: string | null;
    sections: TableSection[];
    /** 下に固定する、系列をまとめた行 */
    total: TableLine | null;
    /** 値の列の見出し */
    valueTitle: string;
    hasShare: boolean;
    /** 累計した値か（期間の列には、足した値でなく期間の終わりの値を出す） */
    cumulative: boolean;
}

export type SortKey = "name" | "value" | "share";
export interface TableSort {
    key: SortKey;
    descending: boolean;
}
/** 合計の表の、開いたときの並び：値の大きい順（系列が多くても、上位の系列から見える） */
export const DEFAULT_SORT: TableSort = { key: "value", descending: true };

/** 見出しを押したあとの並び。同じ見出しなら逆にし、違う見出しなら値は大きい順・名前は凡例の順から始める */
export const nextSort = (sort: TableSort, key: SortKey): TableSort => (sort.key === key ? { key, descending: !sort.descending } : { key, descending: key !== "name" });

type WholesInput = Pick<ViewModel, "legend" | "continuousAxis" | "orientation">;
/** 全体の値（行の総計）が届くまで出せない表か。合計の表と、連続の軸の項目ごとの表（期間の合計にしてよいかも、総計と比べて決める） */
const waitsWholes = ({ legend, continuousAxis }: WholesInput): boolean => legend.form === LEGEND_FORMS.totals || (legend.form === LEGEND_FORMS.items && !!continuousAxis);

/** 全体の値か、上の階層の小計（行の総計と一緒に届く）を使う表か */
export const needsWholes = (viewModel: WholesInput): boolean =>
    waitsWholes(viewModel) ||
    (viewModel.legend.form === LEGEND_FORMS.items && (!!viewModel.legend.levelTotals?.length || (viewModel.orientation === "horizontal" && viewModel.legend.showTotal !== false)));

export function legendTableOf(viewModel: ViewModel): LegendTableModel | null {
    const tables = viewModel.legendTables;
    if (!tables?.length) return null;
    // 全体の値を使う表は、Power BI から届くまで出さない（空の表を見せず、標準の凡例のままにする）
    const arrived = tables.some((table) => [...table.bars, ...table.lines].some((whole) => whole.value !== undefined));
    if (waitsWholes(viewModel) && !arrived) return null;
    const { categoryGroups, compareLayers, legendEntries } = viewModel;
    const layered = compareLayers.length > 1;
    const showTotal = viewModel.legend.showTotal !== false;
    const pointsAt = (index: number, layer: number) => (layer === 0 ? categoryGroups[index]?.points : categoryGroups[index]?.layerPoints?.[layer - 1]);
    const barValueAt = (series: number, layer: number) => (index: number): number | null => {
        const points = pointsAt(index, layer);
        // ふつうは系列の番号の位置にある（系列が多いとき、1 つずつ探さない）
        const point = points?.[series]?.seriesIndex === series ? points[series] : points?.find((d) => d.seriesIndex === series);
        return !point || point.blank || point.blankAsZero ? null : point.value;
    };
    const barLine = (entry: LegendItemInfo, series: number, layer: number, name = entry.name): TableLine => {
        const table = tables[layer];
        const whole = table.bars[series];
        const total = table.total?.value;
        const valueAt = barValueAt(series, layer);
        return {
            key: `${entry.kind}-${layer}-${series}`,
            kind: "row",
            name,
            entry,
            layer,
            whole: whole?.value,
            wholeText: whole?.text ?? "",
            share: table.shareable && total && whole ? (whole.value ?? 0) / total : null,
            cellAt: (index) => {
                const value = valueAt(index);
                return value === null ? "" : table.barText(series, value);
            },
            valueAt,
            ...(table.summable ? { sumOf: (indexes: number[]) => sumBy(valueAt, indexes) } : {}),
            scale: "bar",
            writerOf: (values) => table.barWriter(series, values),
        };
    };
    const totalLine = (layer: number, kind: "head" | "total", name: string, entry?: LegendItemInfo): TableLine => {
        const table = tables[layer];
        const valueAt = (index: number) => table.categoryTotals?.[index]?.value ?? null;
        return {
            key: `${kind}-${layer}`,
            kind,
            name,
            entry,
            layer,
            whole: table.total?.value,
            wholeText: table.total?.text ?? "",
            share: table.shareable ? 1 : null,
            cellAt: (index) => table.categoryTotals?.[index]?.text ?? "",
            valueAt,
            ...(table.summable ? { sumOf: (indexes: number[]) => sumBy(valueAt, indexes) } : {}),
            scale: "bar",
            writerOf: (values) => table.barWriter(0, values),
        };
    };

    const bars = legendEntries.filter((entry) => entry.kind === "bar");
    const lines = legendEntries
        .filter((entry) => entry.kind === "line")
        .map((entry): TableLine => {
            const whole = tables[0].lines[entry.index];
            const valueAt = (index: number) => viewModel.lines[entry.index]?.points[index]?.value ?? null;
            const sumOf = tables[0].lineSums[entry.index];
            return {
                key: `line-${entry.index}`,
                kind: "row",
                name: entry.name,
                entry,
                layer: 0,
                whole: whole?.value,
                wholeText: whole?.text ?? "",
                share: null,
                cellAt: (index) => {
                    const value = valueAt(index);
                    return value === null ? "" : tables[0].lineText(entry.index, value);
                },
                valueAt,
                ...(sumOf ? { sumOf } : {}),
                scale: `line-${entry.index}`,
                writerOf: (values) => tables[0].lineWriter(entry.index, values),
            };
        });
    const layerEntries = compareLayers.map(
        (layer, index): LegendItemInfo =>
            legendEntries.find((entry) => entry.kind === "layer" && entry.index === index) ?? {
                kind: "layer",
                index,
                name: layer.name,
                color: viewModel.series[0]?.color ?? viewModel.columns.fill,
                selectionId: null,
                layerOpacity: layerOpacity(index, compareLayers.length, viewModel.compare.backOpacity),
            }
    );
    const shortLayerNames = layered ? shortNamesOf(compareLayers.map((layer) => layer.name)) : null;
    const layerLineOf = (l: number): TableLine => ({ ...barLine(layerEntries[l], 0, l), short: shortLayerNames?.[l] });
    // レイヤーごとのまとまりでは、そのレイヤーに値の無い系列の行を出さない（収入のまとまりに支出の科目が並ばない）
    const hasValue = (line: TableLine) => (line.whole !== null && line.whole !== undefined) || categoryGroups.some((_, i) => line.cellAt(i) !== "");
    const sections: TableSection[] = [];
    if (layered && viewModel.seriesMode) {
        compareLayers.forEach((layer, l) => {
            if (!tables[l]) return;
            // メジャーごとに並べた棒は、レイヤーを選べない（凡例にもレイヤーの項目が無い）ので印を付けない
            sections.push({ head: { ...totalLine(l, "head", layer.name, viewModel.measureGroups ? undefined : layerEntries[l]), short: shortLayerNames?.[l] }, rows: bars.map((entry) => ({ ...barLine(entry, entry.index, l), indented: true })).filter(hasValue) });
        });
    } else if (layered) {
        // 項目ごとの表は手前から（入りきらないとき、先に実績が見える。上の階層の合計とも同じ順）。合計の表は凡例の順（奥から手前へ、など）
        const order = viewModel.legend.form === LEGEND_FORMS.items ? [] : legendEntries.filter((entry) => entry.kind === "layer").map((entry) => entry.index);
        const shown = order.length ? order : layerEntries.map((_, l) => l);
        sections.push({ rows: shown.filter((l) => tables[l]).map(layerLineOf) });
    } else if (bars.length) {
        sections.push({ rows: bars.map((entry) => barLine(entry, entry.index, 0)) });
    }
    if (lines.length) sections.push({ rows: lines });
    if (!sections.length) return null;

    // 比較レイヤーのまとまりは、見出しの行に合計を出す
    const total = showTotal && !layered && bars.length > 1 && tables[0].total ? totalLine(0, "total", tables[0].additive ? "合計" : "全体") : null;
    // 線は値を足せるか分からない率などなので、線があるときは「全体」
    const additive = !lines.length && tables.every((table) => table.additive);

    // レイヤーの名前・系列をまとめた値・上の階層の合計。系列が 1 つなら、その系列の値をまとめた値とみなす
    const grouped = viewModel.seriesMode;
    const shownLayers = compareLayers.map((_, l) => l).filter((l) => tables[l]);
    const layers = layered ? shownLayers.map((l) => ({ ...layerLineOf(l), key: `sub-${l}`, entry: viewModel.measureGroups ? undefined : layerEntries[l] })) : [];
    const columnLayers = layered ? shownLayers : [0];
    const totals = showTotal && grouped && bars.length > 1 && columnLayers.every((l) => tables[l].total) ? columnLayers.map((l) => totalLine(l, "total", tables[l].additive ? "合計" : "全体")) : [];
    const levels = (viewModel.legend.levelTotals ?? []).flatMap((level): LevelTotal[] => {
        const made = columnLayers.map((l) => {
            const table = tables[l];
            const whole = !!table.total;
            const valueAt = whole ? totalLine(l, "total", "").valueAt : barValueAt(0, l);
            const values = level.runs.map(({ from, to }): number | null => {
                const indexes = Array.from({ length: to - from + 1 }, (_, i) => from + i);
                // 累計は、その階層の最後の値
                if (viewModel.cumulative.enabled) return indexes.map(valueAt).filter((value) => value !== null).pop() ?? null;
                if (!whole && grouped) return null;
                return table.levelWhole(whole && grouped ? null : 0, from, level.depth) ?? (table.summable ? sumBy(valueAt, indexes) : null);
            });
            return { values, texts: values.map((value) => (value === null ? "" : table.barText(0, value))) };
        });
        // 累計のグラフでは、線の階層の値を出さない（棒の「最後の値」と意味がそろわない）
        const lineWholes = viewModel.cumulative.enabled ? [] : lines.flatMap((line) => {
            const j = line.entry!.index;
            const texts = level.runs.map(({ from, to }) => {
                const value = tables[0].lineLevelWhole(j, from, level.depth) ?? line.sumOf?.(Array.from({ length: to - from + 1 }, (_, i) => from + i)) ?? null;
                return value === null ? "" : tables[0].lineText(j, value);
            });
            return texts.some(Boolean) ? [{ key: `level-${level.depth}-${line.key}`, name: `${level.name}（${line.name}）`, texts }] : [];
        });
        const hasBars = made.some(({ values }) => values.some((value) => value !== null));
        if (!hasBars && !lineWholes.length) return [];
        const suffix = viewModel.cumulative.enabled ? "の最後" : columnLayers.every((l) => tables[l].additive) ? "計" : "全体";
        return [{ key: `level-${level.depth}`, name: `${level.name}${suffix}`, runs: level.runs, layers: hasBars ? made : [], lines: lineWholes }];
    });
    const seriesColumns: SeriesColumns[] =
        layered && grouped
            ? [
                  // 見出しの印は、どのレイヤーでもない濃さ（系列の色のまま）にする
                  ...bars.map((entry) => ({ head: { ...barLine(entry, entry.index, 0), key: `head-${entry.index}`, layer: ALL_LAYERS }, cells: columnLayers.map((l) => barLine(entry, entry.index, l)) })),
                  ...lines.map((line) => ({ head: line, cells: [line] })),
              ]
            : sections.flatMap((section) => section.rows).map((line) => ({ head: line, cells: [line] }));
    const wholesArrived = seriesColumns.some(({ cells }) => cells.some((cell) => cell.wholeText !== ""));
    const extras = {
        layers,
        seriesColumns,
        totals,
        levels,
        byLayer: layered && grouped && viewModel.legend.compareLayout === COMPARE_LAYOUTS.layer,
        diffText: layered && columnLayers.length === 2 && !viewModel.measureGroups ? (value: number) => `${value > 0 ? "+" : ""}${tables[0].barText(0, value)}` : null,
        footName: showTotal && wholesArrived ? (additive ? "合計" : "全体") : null,
    };
    return { ...extras, sections, total, valueTitle: additive ? "合計" : "全体", hasShare: viewModel.legend.showShare !== false && tables.some((table) => table.shareable), cumulative: viewModel.cumulative.enabled };
}

/** 行を上から並べる。sort を渡すと、まとまりの中を並べ替える（空白はどちらの向きでも後ろ、同じ値なら凡例の順） */
export function linesOf(model: LegendTableModel, sort?: TableSort): TableLine[] {
    const sorted = (rows: TableLine[]): TableLine[] => {
        if (!sort) return rows;
        if (sort.key === "name") return sort.descending ? [...rows].reverse() : rows;
        const sign = sort.descending ? -1 : 1;
        const empty = (line: TableLine) => line.whole === null || line.whole === undefined;
        return rows
            .map((line, i) => ({ line, i }))
            .sort((a, b) => Number(empty(a.line)) - Number(empty(b.line)) || (empty(a.line) ? 0 : sign * (a.line.whole! - b.line.whole!)) || a.i - b.i)
            .map(({ line }) => line);
    };
    return model.sections.flatMap((section) => [...(section.head ? [section.head] : []), ...sorted(section.rows)]);
}

export const shareText = (share: number | null): string => (share === null ? "" : `${(share * 100).toFixed(1)}%`);

/** 列の端と文字のあいだ (px) */
export const CELL_PAD = 6;
/** スクロールバーに空ける幅 (px)。棒のスクロールの箱と同じ */
export const TABLE_SCROLLBAR = 12;
/** グラフと、右に置いた表のあいだ (px) */
export const TABLE_GAP = 12;
/** 表が取ってよい割合の上限（ビジュアルの幅か高さに対する比）。グラフがつぶれないよう半分まで */
const TABLE_MAX_RATIO = 0.5;
/** 比較レイヤーを隣に並べる、横棒の右の表の上限 */
const COMPARE_MAX_RATIO = 0.65;
/** 名前の列に残す字の数。これより狭くなる大きさでは表を出さない */
const NAME_MIN_CHARACTERS = 3;
/** 名前の列が取ってよい割合の上限（下に置いた表） */
const NAME_MAX_RATIO = 0.3;
/** 幅を測る文字の数の上限。長いものから測る（数万のセルを全部測らない） */
const MEASURE_LIMIT = 200;

/** いちばん広い文字の幅。文字の数が多い順に測る（同じ書体の数字は、文字の数が 2 つ少なければ広くならない） */
export function widestOf(texts: Iterable<string>, font: FontSpec): number {
    const unique = new Set<string>();
    let longest = 0;
    for (const text of texts) {
        longest = Math.max(longest, text.length);
        unique.add(text);
    }
    const candidates = [...unique].filter((text) => text.length >= longest - 2).sort((a, b) => b.length - a.length);
    return Math.max(0, maxOf(candidates.slice(0, MEASURE_LIMIT).map((text) => measureTextWidth(text, font))));
}

export interface TableMetrics {
    font: FontSpec;
    rowHeight: number;
    /** いちばん広い印の幅 */
    glyphColumn: number;
    /** 名前の始まりまでの幅（いちばん広い印と、名前とのあいだ） */
    glyphWidth: number;
}

export function tableMetricsOf(font: FontSpec, glyphWidths: number[]): TableMetrics {
    const glyphColumn = Math.max(legendMarkerRadius(font.size) * 2, maxOf(glyphWidths));
    return {
        font,
        rowHeight: legendRowHeight(font.size),
        glyphColumn,
        glyphWidth: glyphColumn + legendMarkerGap(font.size) + 2,
    };
}

/** 比較レイヤーの名前がそのまま入らないときだけ、共通の先頭を省いて置き直す。表の中で書き方が混ざらないよう、1 つでも入らなければ全部省く */
function fitNames<T extends { cutsNames: boolean }>(hasShort: boolean, make: (short: boolean) => T | null): T | null {
    const full = make(false);
    return hasShort && (!full || full.cutsNames) ? make(true) ?? full : full;
}
const hasShortName = (lines: TableName[]) => lines.some((line) => !!line.short);

const boldOf = (font: FontSpec): FontSpec => ({ ...font, bold: true });
/** 名前の列の幅：そのままの名前が入る幅と、縮めてよい下限（頭の 3 文字と「…」。それより短い名前はそのまま） */
function nameWidthsOf(names: string[], metrics: TableMetrics, indent = 0): { want: number; min: number } {
    const font = boldOf(metrics.font);
    const head = names.map((name) => {
        const parts = graphemesOf(name);
        return parts.length > NAME_MIN_CHARACTERS + 1 ? parts.slice(0, NAME_MIN_CHARACTERS).join("") + "…" : name;
    });
    const pads = indent + metrics.glyphWidth + CELL_PAD * 2;
    return { want: Math.ceil(widestOf(names, font) + pads), min: Math.ceil(widestOf(head, font) + pads) };
}

/** 見出しの行の下に続く行を下げる幅 (px)。1 文字分 */
export const indentOf = (line: Pick<TableLine, "indented">, metrics: TableMetrics): number => (line.indented ? metrics.font.size : 0);

/** 行の名前の列の幅。下げた行は、下げた分も入れる */
function lineNameWidthsOf(lines: Array<TableName & Pick<TableLine, "indented">>, metrics: TableMetrics, short: boolean): { want: number; min: number } {
    const widths = [true, false].flatMap((indented) => {
        const same = lines.filter((line) => !!line.indented === indented);
        return same.length ? [nameWidthsOf(same.map((line) => shownNameOf(line, short)), metrics, indentOf({ indented }, metrics))] : [];
    });
    return { want: maxOf(widths.map(({ want }) => want)), min: maxOf(widths.map(({ min }) => min)) };
}

/** 幅 width の名前の列で、比較レイヤーの名前が切れるか */
function cutsNamesIn(lines: TableName[], metrics: TableMetrics, short: boolean, width: number): boolean {
    const named = lines.filter((line) => !!line.short);
    return named.length > 0 && lineNameWidthsOf(named, metrics, short).want > width;
}

/** 高さ available に入る行の数と、スクロールするか。スクロールするときは件数の行を 1 つ取る */
function rowsIn(count: number, fixed: number, rowHeight: number, available: number): { visible: number; scrolls: boolean } | null {
    if ((count + fixed) * rowHeight <= available) return { visible: count, scrolls: false };
    const visible = Math.floor(available / rowHeight) - fixed - 1;
    return visible >= 1 ? { visible, scrolls: true } : null;
}

/** 比較レイヤーの名前の書き方 */
interface NameFit {
    /** 比較レイヤーの名前の、共通の先頭を省くか */
    shortNames: boolean;
    /** 比較レイヤーの名前が切れるか */
    cutsNames: boolean;
}

export interface TotalsLayout extends NameFit {
    width: number;
    height: number;
    nameWidth: number;
    valueWidth: number;
    /** 0 なら構成比の列を出さない */
    shareWidth: number;
    /** スクロールする行の部分の高さ */
    bodyHeight: number;
    visible: number;
    scrolls: boolean;
}

/** 右に置く合計の表。構成比を外しても幅の半分に入らないか、行が 1 つも入らなければ null */
export function totalsLayoutOf(
    model: LegendTableModel,
    lines: TableLine[],
    title: string,
    metrics: TableMetrics,
    width: number,
    height: number
): TotalsLayout | null {
    return fitNames(hasShortName(lines), (short) => totalsLayoutWith(model, lines, title, metrics, width, height, short));
}

function totalsLayoutWith(model: LegendTableModel, lines: TableLine[], title: string, metrics: TableMetrics, width: number, height: number, short: boolean): TotalsLayout | null {
    const bold = boldOf(metrics.font);
    const all = model.total ? [...lines, model.total] : lines;
    const { want, min } = lineNameWidthsOf([{ name: title }, ...all], metrics, short);
    // 並べ替えの向きの印（▲▼）の分を見出しに足す
    const arrow = metrics.font.size;
    const columnOf = (heading: string, texts: string[]) => Math.ceil(Math.max(measureTextWidth(heading, bold) + arrow, widestOf(texts, bold)) + CELL_PAD * 2);
    const valueWidth = columnOf(model.valueTitle, all.map((line) => line.wholeText));
    const rows = rowsIn(lines.length, model.total ? 2 : 1, metrics.rowHeight, height);
    if (!rows) return null;
    const room = width * TABLE_MAX_RATIO - TABLE_GAP - (rows.scrolls ? TABLE_SCROLLBAR : 0);
    const fullShare = model.hasShare ? columnOf("構成比", all.map((line) => shareText(line.share))) : 0;
    const shareWidth = min + valueWidth + fullShare <= room ? fullShare : 0;
    if (min + valueWidth + shareWidth > room) return null;
    const nameWidth = Math.min(want, room - valueWidth - shareWidth);
    return {
        width: nameWidth + valueWidth + shareWidth + (rows.scrolls ? TABLE_SCROLLBAR : 0),
        height: (rows.visible + (model.total ? 2 : 1) + (rows.scrolls ? 1 : 0)) * metrics.rowHeight,
        nameWidth,
        valueWidth,
        shareWidth,
        bodyHeight: rows.visible * metrics.rowHeight,
        shortNames: short,
        cutsNames: cutsNamesIn(lines, metrics, short, nameWidth),
        ...rows,
    };
}

const CELL_WIDTHS = new WeakMap<LegendTableModel, number>();
/** 項目ごとの表の、いちばん広い値の幅。表ごとに 1 回だけ測る（選択やスクロールの描き直しで、全部のセルの文字を作り直さない） */
function cellsWidthOf(model: LegendTableModel, count: number, font: FontSpec): number {
    const known = CELL_WIDTHS.get(model);
    if (known !== undefined) return known;
    const lines = [...linesOf(model), ...(model.total ? [model.total] : [])];
    const texts = function* (): Generator<string> {
        for (const line of lines) for (let i = 0; i < count; i++) yield line.cellAt(i);
    };
    const width = widestOf(texts(), boldOf(font)) + CELL_PAD * 2;
    CELL_WIDTHS.set(model, width);
    return width;
}

export interface ItemRowsLayout extends NameFit {
    height: number;
    nameWidth: number;
    /** 値が隣と重ならない、カテゴリ 1 つの幅 */
    cellWidth: number;
    bodyHeight: number;
    visible: number;
    scrolls: boolean;
    /** 合計の行の下に固定する、上の階層の合計の行 */
    levels: LevelRow[];
}

/** 縦棒の下の表の、上の階層の合計 1 行 */
export interface LevelRow extends TableName {
    key: string;
    runs: LegendLevel["runs"];
    texts: string[];
}

const levelNameOf = (name: string, layer: TableName | undefined): TableName =>
    layer ? { name: `${name}（${layer.name}）`, short: layer.short && `${name}（${layer.short}）` } : { name };

/** 上の階層の合計の行。棒に近い階層から、比較レイヤーごとに 1 行、続けて線ごとに 1 行 */
const levelRowsOf = (model: LegendTableModel, levels: LevelTotal[], withLines: boolean): LevelRow[] =>
    levels.flatMap((level) => [
        ...level.layers.map(({ texts }, l) => ({ key: `${level.key}-${l}`, ...levelNameOf(level.name, model.layers[l]), runs: level.runs, texts })),
        ...(withLines ? level.lines.map((line) => ({ ...line, runs: level.runs })) : []),
    ]);

/** 縦棒の下に置く項目ごとの表。上の階層の合計の行が入らなければ、棒から遠い階層から、線の行、棒の行の順に外す。高さは半分まで（whole なら上限を見ない）。名前の列か 1 列も入らなければ null */
export function itemRowsLayoutOf(
    model: LegendTableModel,
    lines: TableLine[],
    count: number,
    metrics: TableMetrics,
    width: number,
    height: number,
    whole = false
): ItemRowsLayout | null {
    return fitNames(hasShortName([...lines, ...model.layers]), (short) => itemRowsLayoutWith(model, lines, count, metrics, width, height, whole, short));
}

function itemRowsLayoutWith(model: LegendTableModel, lines: TableLine[], count: number, metrics: TableMetrics, width: number, height: number, whole: boolean, short: boolean): ItemRowsLayout | null {
    for (let kept = model.levels.length; kept >= 0; kept--) {
        for (const withLines of [true, false]) {
            const layout = rowsLayoutWith(model, lines, levelRowsOf(model, model.levels.slice(0, kept), withLines), count, metrics, width, height, whole, short);
            if (layout) return layout;
        }
    }
    return null;
}

function rowsLayoutWith(model: LegendTableModel, lines: TableLine[], levels: LevelRow[], count: number, metrics: TableMetrics, width: number, height: number, whole: boolean, short: boolean): ItemRowsLayout | null {
    const fixed = (model.total ? 1 : 0) + levels.length;
    const rows = whole ? { visible: lines.length, scrolls: false } : rowsIn(lines.length, fixed, metrics.rowHeight, height * TABLE_MAX_RATIO);
    if (!rows) return null;
    const named = [...lines, ...(model.total ? [model.total] : []), ...levels];
    const { want, min } = lineNameWidthsOf(named, metrics, short);
    const bold = boldOf(metrics.font);
    // 上の階層の値は、その階層の棒の幅の中に入れる
    const levelCell = maxOf(levels.flatMap(({ runs, texts }) => runs.map(({ from, to }, k) => (measureTextWidth(texts[k], bold) + CELL_PAD * 2) / (to - from + 1))));
    const cellWidth = Math.ceil(Math.max(cellsWidthOf(model, count, metrics.font), levelCell));
    const nameWidth = Math.min(want, Math.max(min, width * NAME_MAX_RATIO));
    if (nameWidth > width * TABLE_MAX_RATIO || nameWidth + cellWidth > width - TABLE_SCROLLBAR) return null;
    return {
        height: (rows.visible + fixed + (rows.scrolls ? 1 : 0)) * metrics.rowHeight,
        nameWidth,
        cellWidth,
        bodyHeight: rows.visible * metrics.rowHeight,
        levels,
        shortNames: short,
        cutsNames: cutsNamesIn(named, metrics, short, nameWidth),
        ...rows,
    };
}

/**
 * 連続の軸で、縦棒の下に置く表の高さと名前の列。値の列は、描く範囲の幅が決まってから選ぶ（periodTable.ts）。
 * 見出しの行も固定する。名前の列か 1 行も入らなければ null
 */
export function periodRowsLayoutOf(model: LegendTableModel, lines: TableLine[], metrics: TableMetrics, width: number, height: number, whole = false): PeriodRowsLayout | null {
    return fitNames(hasShortName(lines), (short) => periodRowsLayoutWith(model, lines, metrics, width, height, whole, short));
}

type PeriodRowsLayout = Omit<ItemRowsLayout, "cellWidth" | "levels">;
function periodRowsLayoutWith(model: LegendTableModel, lines: TableLine[], metrics: TableMetrics, width: number, height: number, whole: boolean, short: boolean): PeriodRowsLayout | null {
    const all = model.total ? [...lines, model.total] : lines;
    const fixed = model.total ? 2 : 1;
    const rows = whole ? { visible: lines.length, scrolls: false } : rowsIn(lines.length, fixed, metrics.rowHeight, height * TABLE_MAX_RATIO);
    if (!rows) return null;
    const { want, min } = lineNameWidthsOf(all, metrics, short);
    const nameWidth = Math.min(want, Math.max(min, width * NAME_MAX_RATIO));
    if (nameWidth > width * TABLE_MAX_RATIO) return null;
    return { height: (rows.visible + fixed + (rows.scrolls ? 1 : 0)) * metrics.rowHeight, nameWidth, bodyHeight: rows.visible * metrics.rowHeight, shortNames: short, cutsNames: cutsNamesIn(lines, metrics, short, nameWidth), ...rows };
}

/** 横棒の右の表の、見出し 1 つぶんの列 */
export interface ColumnGroup extends TableName {
    key: string;
    /** 見出しの印と選択に使う系列。無ければ名前だけ */
    head?: TableLine;
    cells: ColumnCell[];
    /** 上の階層の列。値はカテゴリごとでなく、この範囲ごと */
    runs?: LegendLevel["runs"];
    strong: boolean;
    /** 比較レイヤーごとに並べるときの、上の段の見出し（続く列で同じもの） */
    band?: ColumnBand;
}

export interface ColumnBand extends TableName {
    key: string;
    layerLine?: TableLine;
}

/** 値 1 列。名前は 2 段目の見出し（比較レイヤーの名前・差）で、無ければ空 */
export interface ColumnCell extends TableName {
    /** 押したときに選ぶ比較レイヤー */
    layerLine?: TableLine;
    /** マウスを乗せたときに目立たせる系列 */
    line?: TableLine;
    /** 奥の比較レイヤーの値（薄く書く） */
    soft: boolean;
    /** カテゴリか、runs の番号ごとの文字 */
    textAt: (index: number) => string;
    /** いちばん下の行の文字 */
    foot: string;
}

interface ColumnGroups {
    series: ColumnGroup[];
    /** 上の階層の合計。棒に近い階層から */
    levels: ColumnGroup[];
    /** 線の、上の階層の値 */
    lineLevels: ColumnGroup[];
    total: ColumnGroup | null;
}

const DIFF_NAME = "差";
const COLUMN_GROUPS = new WeakMap<LegendTableModel, ColumnGroups>();
function columnGroupsOf(model: LegendTableModel): ColumnGroups {
    const known = COLUMN_GROUPS.get(model);
    if (known) return known;
    const { layers, diffText } = model;
    const layerAt = (l: number, cells: number) => (cells === layers.length ? layers[l] : undefined);
    const diffOf = (front: number | null | undefined, back: number | null | undefined) =>
        diffText && typeof front === "number" && typeof back === "number" ? diffText(front - back) : "";
    const withDiff = (cells: ColumnCell[], textAt: (index: number) => string, foot: string): ColumnCell[] => (diffText ? [...cells, { name: DIFF_NAME, soft: false, textAt, foot }] : cells);
    const lineCells = (cells: TableLine[]): ColumnCell[] =>
        cells.map((line, l) => {
            const layer = layerAt(l, cells.length);
            return { name: layer?.name ?? "", short: layer?.short, layerLine: layer, line: line.kind === "row" ? line : undefined, soft: !!layer && l > 0, textAt: line.cellAt, foot: line.wholeText };
        });
    const { totals } = model;
    const lineLevelsOf = (level: LevelTotal): ColumnGroup[] =>
        level.lines.map(({ key, name, texts }) => ({ key, name, runs: level.runs, strong: true, cells: [{ name: "", soft: false, textAt: (k) => texts[k], foot: "" }] }));
    if (model.byLayer) {
        // 上の階層の合計と合計も、レイヤーごとのまとまりの中に置く。差は最後のまとまりにする
        const summaries = (band: ColumnBand, soft: boolean, levelText: (level: LevelTotal, k: number) => string, totalText: (i: number) => string, foot: string): ColumnGroup[] => [
            ...model.levels.filter(({ layers }) => layers.length).map((level) => ({ key: `${level.key}-${band.key}`, name: level.name, runs: level.runs, strong: true, band, cells: [{ name: "", soft, textAt: (k: number) => levelText(level, k), foot: "" }] })),
            ...(totals.length ? [{ key: `total-${band.key}`, name: totals[0].name, strong: true, band, cells: [{ name: "", soft, textAt: totalText, foot }] }] : []),
        ];
        const single = (line: TableLine, soft: boolean, band?: ColumnBand): ColumnGroup => ({ key: line.key, name: line.name, short: line.short, head: line, strong: false, band, cells: [{ name: "", line, soft, textAt: line.cellAt, foot: line.wholeText }] });
        const compared = model.seriesColumns.filter(({ cells }) => cells.length === layers.length);
        const made: ColumnGroups = {
            series: [
                ...layers.flatMap((layer, l) => {
                    const band = { key: layer.key, name: layer.name, short: layer.short, layerLine: layer };
                    return [...compared.map(({ cells }) => single(cells[l], l > 0, band)), ...summaries(band, l > 0, (level, k) => level.layers[l].texts[k], (i) => totals[l].cellAt(i), totals[l]?.wholeText ?? "")];
                }),
                ...(diffText
                    ? summaries({ key: "diff", name: DIFF_NAME }, false, (level, k) => diffOf(level.layers[0].values[k], level.layers[1].values[k]), (i) => diffOf(totals[0].valueAt(i), totals[1].valueAt(i)), diffOf(totals[0]?.whole, totals[1]?.whole))
                    : []),
                ...model.seriesColumns.filter(({ cells }) => cells.length !== layers.length).map(({ head }) => single(head, false)),
                ...model.levels.flatMap(lineLevelsOf),
            ],
            levels: [],
            lineLevels: [],
            total: null,
        };
        COLUMN_GROUPS.set(model, made);
        return made;
    }
    const groups: ColumnGroups = {
        series: model.seriesColumns.map(({ head, cells }) => ({ key: head.key, name: head.name, short: head.short, head, cells: lineCells(cells), strong: false })),
        levels: model.levels.flatMap((level) =>
            level.layers.length
                ? [
                      {
                          key: level.key,
                          name: level.name,
                          runs: level.runs,
                          strong: true,
                          cells: withDiff(
                              level.layers.map(({ texts }, l) => ({ name: layers[l]?.name ?? "", short: layers[l]?.short, layerLine: layers[l], soft: l > 0, textAt: (k: number) => texts[k], foot: "" })),
                              (k) => diffOf(level.layers[0].values[k], level.layers[1]?.values[k]),
                              ""
                          ),
                      },
                  ]
                : []
        ),
        lineLevels: model.levels.flatMap(lineLevelsOf),
        total: totals.length
            ? {
                  key: "total",
                  name: totals[0].name,
                  strong: true,
                  cells: withDiff(lineCells(totals), (i) => diffOf(totals[0].valueAt(i), totals[1]?.valueAt(i)), diffOf(totals[0].whole, totals[1]?.whole)),
              }
            : null,
    };
    COLUMN_GROUPS.set(model, groups);
    return groups;
}

/** 幅を決めた見出し 1 つぶんの列。left は、スクロールする部分か固定した部分の左の端から */
export interface PlacedGroup extends ColumnGroup {
    left: number;
    width: number;
    cellWidth: number;
}

export interface ItemColumnsLayout extends NameFit {
    width: number;
    /** 系列の列。入りきらなければ横にスクロールする。固定する列で系列が見えなくなる幅では、上の階層の合計と合計もここに続ける */
    series: PlacedGroup[];
    /** 右に固定する、上の階層の合計と、系列をまとめた値の列 */
    fixed: PlacedGroup[];
    fixedWidth: number;
    /** 横にスクロールする系列の列の部分の幅 */
    bodyWidth: number;
    /** いちばん下の行の名前の幅。行を出さなければ 0 */
    leadWidth: number;
    /** 見出しの段の数（比較レイヤーがあれば 2） */
    tiers: number;
    headHeight: number;
    /** 描く範囲の下に要る高さ（全体の値の行とスクロールバー） */
    footHeight: number;
    /** 値が隣の行と重ならない、カテゴリ 1 つの高さ */
    cellHeight: number;
    visible: number;
    scrolls: boolean;
    /** 入りきらない数の単位 */
    unit: string;
}

/** 比較レイヤーを並べたまとまりの、隣とのあいだ (px) */
export const COLUMN_GROUP_GAP = 10;
/** 値 1 列の幅。比較レイヤーの名前をそのまま書くときと、省くとき */
const COLUMN_WIDTHS = { full: new WeakMap<ColumnGroup, number>(), short: new WeakMap<ColumnGroup, number>() };

/** 横棒の右に置く項目ごとの表。系列を列にする。幅は半分まで（whole なら上限を見ない）。1 列も入らなければ null */
export function itemColumnsLayoutOf(model: LegendTableModel, count: number, metrics: TableMetrics, width: number, whole = false): ItemColumnsLayout | null {
    return fitNames(hasShortName(model.layers), (short) => itemColumnsLayoutWith(model, count, metrics, width, whole, short));
}

/** 横棒の右の表の見出しで、比較レイヤーの名前が切れるか（幅は LegendTableView.tsx の見出しと同じ） */
function cutsColumnNames(groups: PlacedGroup[], bodyWidth: number, metrics: TableMetrics, short: boolean): boolean {
    const bold = boldOf(metrics.font);
    const bands = new Map<string, { band: ColumnBand; width: number }>();
    for (const { band, width } of groups) if (band) bands.set(band.key, { band, width: (bands.get(band.key)?.width ?? -CELL_PAD) + width });
    const cuts = (named: TableName, font: FontSpec, room: number) => !!named.short && measureTextWidth(shownNameOf(named, short), font) > room;
    return (
        groups.some(
            (group) =>
                cuts(group, group.strong ? bold : metrics.font, group.width - (group.head?.entry ? metrics.glyphWidth : 0) - CELL_PAD * 2) ||
                group.cells.some((cell) => cuts(cell, metrics.font, group.cellWidth - CELL_PAD))
        ) || [...bands.values()].some(({ band, width }) => cuts(band, bold, Math.min(width, bodyWidth) - CELL_PAD))
    );
}

function itemColumnsLayoutWith(model: LegendTableModel, count: number, metrics: TableMetrics, width: number, whole: boolean, short: boolean): ItemColumnsLayout | null {
    const { series, levels, lineLevels, total } = columnGroupsOf(model);
    if (!series.length) return null;
    const bold = boldOf(metrics.font);
    const pads = CELL_PAD * 2;
    /** 値 1 列の幅。表ごとに 1 回だけ測る */
    const widths = short ? COLUMN_WIDTHS.short : COLUMN_WIDTHS.full;
    const cellOf = (group: ColumnGroup): number => {
        const known = widths.get(group);
        if (known !== undefined) return known;
        const texts = function* (): Generator<string> {
            for (const cell of group.cells) {
                yield cell.foot;
                for (let i = 0; i < (group.runs?.length ?? count); i++) yield cell.textAt(i);
            }
        };
        const values = widestOf(texts(), bold);
        // 2 段目の見出しは、値の幅の 1.5 倍までに縮める（長い名前で列を広げない）
        const made = Math.max(values, Math.min(widestOf(group.cells.map((cell) => shownNameOf(cell, short)), bold), Math.max(values, metrics.font.size * 2) * 1.5)) + pads;
        widths.set(group, made);
        return made;
    };
    const tiers = [...series, ...levels, ...(total ? [total] : [])].some((group) => group.cells.length > 1 || group.band) ? 2 : 1;
    const gapOf = (group: ColumnGroup) => (group.cells.length > 1 ? COLUMN_GROUP_GAP : 0);
    const place = (group: ColumnGroup, left: number, wide: number): PlacedGroup => ({ ...group, left, width: wide, cellWidth: (wide - gapOf(group)) / group.cells.length });
    // 名前は、値の幅か、頭の 3 文字が入る幅の 2 倍までに縮める（長い名前 1 つで列を広げない）
    const seriesWidthOf = (groups: ColumnGroup[]): number => {
        const nameWidths = [true, false].flatMap((marked) => {
            const names = groups.filter((group) => !!group.head?.entry === marked).map((group) => shownNameOf(group, short));
            return names.length ? [nameWidthsOf(names, marked ? metrics : { ...metrics, glyphWidth: 0 })] : [];
        });
        const cells = maxOf(groups.map(cellOf));
        return Math.ceil(maxOf([...nameWidths.map(({ want, min }) => Math.min(want, min * 2)), ...groups.map((group) => group.cells.length * cells + gapOf(group))]));
    };
    /** 自分の値と名前だけで幅を決める列（線の、上の階層の値） */
    const isOwnWidth = (group: ColumnGroup) => !!group.runs && !group.band;
    // 値の列の数が同じ系列は、同じ幅にする（比較レイヤーの無い線は、棒の系列より狭い）
    const evenSeries = series.filter((group) => !isOwnWidth(group));
    const seriesWidths = new Map([...new Set(evenSeries.map((group) => group.cells.length))].map((n) => [n, seriesWidthOf(evenSeries.filter((group) => group.cells.length === n))]));
    const placeAll = (groups: ColumnGroup[], widthOf: (group: ColumnGroup) => number): PlacedGroup[] => {
        let left = 0;
        return groups.map((group) => {
            const placed = place(group, left, widthOf(group));
            left += placed.width;
            return placed;
        });
    };
    const summaryWidthOf = (group: ColumnGroup) => Math.ceil(Math.max(measureTextWidth(group.name, bold) + pads, group.cells.length * cellOf(group) + gapOf(group)));
    const leadWidth = model.footName ? Math.ceil(measureTextWidth(model.footName, bold) + pads) : 0;
    /** 上の階層の合計の「差」を外した列（差は合計の列に残る） */
    const plainLevels = levels.map((group) => {
        const cells = group.cells.filter((cell) => cell.name !== DIFF_NAME || cell.layerLine);
        return cells.length < group.cells.length ? { ...group, cells } : group;
    });
    /** moved は、固定せずに系列の列に続けて置く列。minimum は、見えていてほしい列の数 */
    const layoutWith = (fixedGroups: ColumnGroup[], moved: ColumnGroup[], minimum: number): ItemColumnsLayout | null => {
        const fixed = placeAll(fixedGroups, summaryWidthOf);
        const fixedWidth = fixed.reduce((sum, group) => sum + group.width, 0);
        const placed = placeAll([...series, ...moved], (group) => (moved.includes(group) || isOwnWidth(group) ? summaryWidthOf(group) : seriesWidths.get(group.cells.length)!));
        // 比較レイヤーを並べる表は列が倍になるので、幅の上限を広げる
        const room = width * (tiers > 1 ? COMPARE_MAX_RATIO : TABLE_MAX_RATIO) - TABLE_GAP - fixedWidth - leadWidth;
        const visible = whole ? placed.length : placed.filter((group) => group.left + group.width <= room).length;
        const widest = maxOf(placed.map((group) => group.width));
        if (visible < Math.min(minimum, placed.length) || (!whole && widest > room)) return null;
        const scrolls = visible < placed.length;
        // いちばん広い列も、スクロールすれば全部見える幅にする
        const bodyWidth = Math.max(placed[visible - 1].left + placed[visible - 1].width, widest);
        return {
            width: leadWidth + bodyWidth + fixedWidth,
            series: placed,
            fixed,
            fixedWidth,
            bodyWidth,
            leadWidth,
            tiers,
            // 見出しの上に、入りきらない列の数を書く行を取る
            headHeight: metrics.rowHeight * (tiers + (scrolls ? 1 : 0)),
            footHeight: (model.footName ? metrics.rowHeight : 0) + (scrolls ? TABLE_SCROLLBAR : 0),
            cellHeight: metrics.rowHeight,
            visible,
            scrolls,
            shortNames: short,
            cutsNames: cutsColumnNames([...placed, ...fixed], bodyWidth, metrics, short),
            unit: model.byLayer || (moved.length && tiers === 1) ? "列" : moved.length ? "項目" : "件",
        };
    };
    const totals = total ? [total] : [];
    // 全部見えるなら、上の階層の「差」を外す
    for (const candidate of [levels, plainLevels]) {
        const layout = layoutWith([...candidate, ...lineLevels, ...totals], [], 1);
        if (layout && !layout.scrolls) return layout;
    }
    // 入りきらなければ、線の階層の値、上の階層の合計、合計の順に、系列の後ろへ移してスクロールで見せる。
    // 上の階層の合計を固定するのは、系列が全部見えるか、差を残しても 2 つは見えるとき
    return (
        layoutWith([...levels, ...totals], lineLevels, series.length) ??
        layoutWith([...plainLevels, ...totals], lineLevels, series.length) ??
        layoutWith([...levels, ...totals], lineLevels, Math.min(2, series.length)) ??
        layoutWith([...plainLevels, ...totals], lineLevels, Math.min(2, series.length)) ??
        layoutWith(totals, [...levels, ...lineLevels], 1) ??
        layoutWith([], [...levels, ...lineLevels, ...totals], 1)
    );
}
