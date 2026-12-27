"use strict";

import * as React from "react";

import {
    CELL_PAD,
    ItemColumnsLayout,
    COLUMN_GROUP_GAP,
    indentOf,
    ColumnBand,
    ColumnCell,
    ItemRowsLayout,
    LegendTableModel,
    LevelRow,
    PlacedGroup,
    shareText,
    shownNameOf,
    SortKey,
    TableLine,
    TableMetrics,
    TableSort,
    TotalsLayout,
} from "./legendTable";
import { TableColumns } from "./periodTable";
import { legendBaselineOf } from "./shared/legend";
import { maxOf } from "./shared/minMax";
import { selectKeyDown, selectKeyProps } from "./shared/keyboard";
import { fontStyleOf } from "./shared/textStyle";
import { FontSpec, measureTextWidth, PT_TO_PX } from "./shared/text";

/**
 * 凡例の表。行と大きさは legendTable.ts で決め、ここでは描くだけ。
 * 字も線も SVG で描く（「画像としてコピー」が写すのは SVG だけ）。スクロールする箱だけ HTML で置く。
 * 見出しと、系列をまとめた行・列は、スクロールする箱の外に固定する
 */
export interface TableContext {
    /** 表の印（data-table の値）。スタイルの規則をこの表だけに当てる（画像にするときに描き直す表には当てない） */
    id: string;
    metrics: TableMetrics;
    color: string;
    highContrast: boolean;
    interactive: boolean;
    truncate: (text: string, width: number, font: FontSpec) => string;
    /** 印を描く。x は左の端、y は行の縦の真ん中 */
    glyph: (line: TableLine, x: number, y: number) => React.ReactNode;
    selectable: (line: TableLine) => boolean;
    selected: (line: TableLine) => boolean;
    select: (line: TableLine, multi: boolean) => void;
    clear?: () => void;
    /** マウスを乗せた行の系列を、グラフの中で目立たせる（離れたら null） */
    hover: (line: TableLine | null) => void;
}

/** スクロールする箱（画像のコピーが、隠れた分を広げるのに探す） */
export const TABLE_SCROLL_CLASS = "unit-bar-table-scroll";
const RULE_OPACITY = 0.3;
/** 上の階層の値の上に引く線の、隣の線とのすき間の半分 (px) */
const RUN_INSET = 4;

const countText = (count: number, visible: number, unit = "件") => `${count} ${unit}中 ${visible} ${unit}を表示`;
const isStrong = (line: Pick<TableLine, "kind">) => line.kind !== "row";

interface CellTextProps {
    context: TableContext;
    text: string;
    x: number;
    y: number;
    strong?: boolean;
    anchor?: "start" | "middle" | "end";
    /** カテゴリの番号（項目ごとの表の値）か、上の階層の範囲の印 */
    index?: number | string;
    /** 奥の比較レイヤーの値を薄く書く */
    soft?: boolean;
}
/** 奥の比較レイヤーの値の濃さ。白い地の既定の文字色で、読みやすさの目安（4.5:1）を保つ */
const SOFT_OPACITY = 0.85;

function CellText({ context, text, x, y, strong = false, anchor = "end", index, soft = false }: CellTextProps) {
    const { font } = context.metrics;
    if (!text) return null;
    return (
        <text
            x={x}
            y={legendBaselineOf(y, font.size)}
            textAnchor={anchor}
            className="unit-bar-table-text"
            data-cell={index}
            style={{ ...fontStyleOf({ ...font, size: font.size / PT_TO_PX, bold: font.bold || strong }), fill: context.color, ...(soft && !context.highContrast ? { fillOpacity: SOFT_OPACITY } : {}) }}
        >
            {text}
        </text>
    );
}

/** 印と名前。width は名前の列の幅 */
function NameText({ context, line, x, y, width, short }: { context: TableContext; line: Pick<TableLine, "kind" | "name"> & Partial<TableLine>; x: number; y: number; width: number; short: boolean }) {
    const { font, glyphWidth } = context.metrics;
    const strong = isStrong(line);
    // 印の無い行（合計・メジャーの見出し）の名前は、印の位置から始める
    const indent = indentOf(line, context.metrics);
    const lead = indent + (line.entry ? glyphWidth : 0);
    const text = context.truncate(shownNameOf(line, short), width - lead - CELL_PAD * 2, { ...font, bold: font.bold || strong });
    return (
        <>
            {line.entry && context.glyph(line as TableLine, x + CELL_PAD + indent, y)}
            <CellText context={context} text={text} x={x + CELL_PAD + lead} y={y} strong={strong} anchor="start" />
            {text !== line.name && <title>{line.name}</title>}
        </>
    );
}

/** 行の当たり。押すと凡例の項目と同じ選び方をする */
function hitProps(context: TableContext, line: TableLine) {
    if (line.kind === "total" || !line.entry) return {};
    const selectable = context.interactive && context.selectable(line);
    return {
        onMouseEnter: () => context.hover(line),
        onMouseLeave: () => context.hover(null),
        ...(selectable
            ? {
                  onClick: (e: React.MouseEvent) => {
                      e.stopPropagation();
                      context.select(line, e.ctrlKey || e.metaKey);
                  },
              }
            : {}),
    };
}

/** 名前の行を一覧の選択肢にする属性（読み上げとキーの操作。標準の凡例の項目と同じ） */
function optionProps(context: TableContext, line: TableLine, label: string) {
    if (line.kind === "total") return { "aria-label": label };
    const selectable = context.interactive && !!line.entry && context.selectable(line);
    return {
        role: "option",
        "aria-label": label,
        ...(selectable
            ? { tabIndex: 0, "aria-selected": context.selected(line), onKeyDown: selectKeyDown((multi) => context.select(line, multi), context.clear) }
            : { "aria-disabled": true }),
    };
}

const rowClass = (context: TableContext, line: TableLine) =>
    `unit-bar-table-row${context.interactive && line.entry && context.selectable(line) ? " legend-item" : ""}`;

const Hit = ({ x = 0, y, width, height, color }: { x?: number; y: number; width: number; height: number; color: string }) => (
    <rect className="unit-bar-table-hit" x={x} y={y} width={Math.max(0, width)} height={height} style={{ color }} />
);

const Rule = ({ x1, x2, y, color }: { x1: number; x2: number; y: number; color: string }) => (
    <line className="unit-bar-table-rule" x1={x1} x2={x2} y1={y} y2={y} stroke={color} strokeOpacity={RULE_OPACITY} strokeWidth={1} shapeRendering="crispEdges" />
);

const absolute = (left: number, top: number, width: number, height: number): React.CSSProperties => ({
    position: "absolute",
    left,
    top,
    width: Math.max(0, width),
    height: Math.max(0, height),
});

/** 行（か列）の始まりで止まるようにする印。途中で止まって、端の行が切れたままにならない */
const SnapMark = ({ style }: { style: React.CSSProperties }) => <div aria-hidden={true} style={{ ...style, scrollSnapAlign: "start", pointerEvents: "none" }} />;
const RowSnapMarks = ({ count, size }: { count: number; size: number }) => (
    <>
        {Array.from({ length: count }, (_, i) => (
            <SnapMark key={i} style={absolute(0, i * size, 1, size)} />
        ))}
    </>
);

/** 合計の表。グラフの右に置く */
export function TotalsTable(props: {
    context: TableContext;
    model: LegendTableModel;
    lines: TableLine[];
    layout: TotalsLayout;
    title: string;
    sort: TableSort;
    onSort: (key: SortKey) => void;
    left: number;
    top: number;
}) {
    const { context, model, lines, layout, title, sort, onSort } = props;
    const { rowHeight, font } = context.metrics;
    const { nameWidth, valueWidth, shareWidth } = layout;
    const columns = nameWidth + valueWidth + shareWidth;
    const valueRight = nameWidth + valueWidth - CELL_PAD;
    const shareRight = columns - CELL_PAD;
    const rowOf = (line: TableLine, y: number) => {
        const label = [line.name, line.wholeText && `${model.valueTitle} ${line.wholeText}`, shareWidth > 0 && line.share !== null && `構成比 ${shareText(line.share)}`].filter(Boolean).join(" ");
        return (
            <g key={line.key} className={rowClass(context, line)} {...hitProps(context, line)} {...optionProps(context, line, label)}>
                <Hit y={y} width={columns} height={rowHeight} color={context.color} />
                <NameText context={context} line={line} x={0} y={y + rowHeight / 2} width={nameWidth} short={layout.shortNames} />
                <CellText context={context} text={line.wholeText} x={valueRight} y={y + rowHeight / 2} strong={isStrong(line)} />
                {shareWidth > 0 && <CellText context={context} text={shareText(line.share)} x={shareRight} y={y + rowHeight / 2} strong={isStrong(line)} />}
            </g>
        );
    };
    /** 見出し。押すと並べ替え、今の並びの列に向きの印を付ける */
    const headOf = (key: SortKey, text: string, x: number, width: number) => {
        const active = sort.key === key;
        const arrow = active ? (sort.descending ? "▼" : "▲") : "";
        const start = key === "name";
        const shown = context.truncate(text, width - CELL_PAD * 2 - (active ? font.size : 0), { ...font, bold: true });
        const order = active ? (key === "name" ? (sort.descending ? "凡例の逆の順" : "凡例の順") : sort.descending ? "大きい順" : "小さい順") : "";
        const label = `${text || "名前"}で並べ替え${order && `（今は${order}）`}`;
        return (
            <g
                key={key}
                className="unit-bar-table-sort"
                onClick={(e) => {
                    e.stopPropagation();
                    if (context.interactive) onSort(key);
                }}
                {...(context.interactive ? selectKeyProps({ label, onSelect: () => onSort(key), onClear: context.clear }) : { "aria-label": text })}
            >
                <Hit x={x} y={0} width={width} height={rowHeight} color={context.color} />
                <CellText context={context} text={start ? `${shown}${arrow}` : `${arrow}${shown}`} x={start ? x + CELL_PAD : x + width - CELL_PAD} y={rowHeight / 2} strong anchor={start ? "start" : "end"} />
            </g>
        );
    };
    const bodyTop = rowHeight;
    const totalTop = bodyTop + layout.bodyHeight;
    const captionTop = totalTop + (model.total ? rowHeight : 0);
    return (
        <div className="unit-bar-table" data-table={context.id} style={absolute(props.left, props.top, layout.width, layout.height)} role="group" aria-label="凡例の表">
            <svg width={columns} height={rowHeight} style={absolute(0, 0, columns, rowHeight)} role="group" aria-label="並べ替え">
                {headOf("name", title, 0, nameWidth)}
                {headOf("value", model.valueTitle, nameWidth, valueWidth)}
                {shareWidth > 0 && headOf("share", "構成比", nameWidth + valueWidth, shareWidth)}
                <Rule x1={0} x2={columns} y={rowHeight - 0.5} color={context.color} />
            </svg>
            <div className={TABLE_SCROLL_CLASS} style={{ ...absolute(0, bodyTop, layout.width, layout.bodyHeight), overflowX: "hidden", overflowY: layout.scrolls ? "auto" : "hidden", scrollSnapType: "y mandatory" }}>
                {layout.scrolls && <RowSnapMarks count={lines.length} size={rowHeight} />}
                <svg width={columns} height={lines.length * rowHeight} style={{ display: "block" }} role="listbox" aria-multiselectable={true} aria-label="凡例の項目">
                    {lines.map((line, i) => rowOf(line, i * rowHeight))}
                </svg>
            </div>
            {model.total && (
                <svg width={columns} height={rowHeight} style={absolute(0, totalTop, columns, rowHeight)} role="group" aria-label="合計の行">
                    {rowOf(model.total, 0)}
                    <Rule x1={0} x2={columns} y={0.5} color={context.color} />
                </svg>
            )}
            {layout.scrolls && <Caption context={context} count={lines.length} visible={layout.visible} left={0} top={captionTop} width={columns} />}
        </div>
    );
}

/** 入りきらない行の数。印刷や PDF ではスクロールできないので、抜けがあることを文字で出す */
function Caption({ context, count, visible, unit, left, top, width }: { context: TableContext; count: number; visible: number; unit?: string; left: number; top: number; width: number }) {
    const { font, rowHeight } = context.metrics;
    return (
        <svg className="unit-bar-table-count" width={width} height={rowHeight} style={absolute(left, top, width, rowHeight)} role="group" aria-label="表示している行の数">
            <CellText context={context} text={context.truncate(countText(count, visible, unit), width - CELL_PAD * 2, font)} x={CELL_PAD} y={rowHeight / 2} anchor="start" />
        </svg>
    );
}

/**
 * 端で切れている値を隠す規則。右の桁が切れた数は、違う数に読める（1.35 が 1.3 に見える）ので、全部見えるまで出さない。
 * attribute は値に付けた番号の属性（data-cell はカテゴリ、data-column は系列の列）
 */
const cutRuleOf = (id: string, attribute: "data-cell" | "data-column", cut: Array<number | string>): string =>
    cut.length ? `${cut.map((i) => `.unit-bar-table[data-table="${id}"] [${attribute}="${i}"]`).join(",")} { visibility: hidden; }` : "";

/** 棒の位置（カテゴリの軸の向き）。項目ごとの表の値をそろえる */
export interface ItemGeometry {
    /** プロットの始まり（縦棒は左の端の x、横棒は上の端の y） */
    start: number;
    /** 見えているプロットの長さ */
    view: number;
    /** スクロールする中身の長さ */
    content: number;
    /** i 番目のカテゴリの中心（中身の始まりから） */
    centerOf: (index: number) => number;
    step: number;
    count: number;
}

/** 上の階層の値 1 つの範囲。at は真ん中、id は端で切れたときに隠すための印 */
interface RunBox {
    id: string;
    index: number;
    from: number;
    to: number;
    at: number;
}
const runBoxesOf = (key: string, runs: LevelRow["runs"], { centerOf, step }: ItemGeometry): RunBox[] =>
    runs.map(({ from, to }, k) => {
        const [start, end] = [centerOf(from) - step / 2, centerOf(to) + step / 2];
        return { id: `${key}-${k}`, index: k, from: start, to: end, at: (start + end) / 2 };
    });

/**
 * 棒のスクロールに表を合わせる。戻り値は、値を描くカテゴリの番号（見えている範囲と前後に 1 画面ずつ。数万のカテゴリの値を全部描かない）。
 * panes は中身を切る箱で、棒のスクロールの箱と同じ位置へ動かす。textSize は値の文字の、カテゴリの向きの長さ
 */
function useFollowScroll(
    context: TableContext,
    scroller: React.RefObject<HTMLElement>,
    panes: Array<React.RefObject<HTMLElement>>,
    axis: "x" | "y",
    geometry: ItemGeometry,
    textSize: number,
    /** 上の階層の値（印と真ん中と、カテゴリの向きの長さ） */
    marks: Array<{ id: string; at: number; size: number }> = []
): { shown: number[]; cutStyle: React.ReactElement } {
    const { view, count, centerOf, step } = geometry;
    const cutRef = React.useRef<HTMLStyleElement>(null);
    // 半画面ごとに描き直す（スクロールのたびに描き直さない）
    const half = Math.max(1, view / 2);
    const [page, setPage] = React.useState(0);
    React.useLayoutEffect(() => {
        const box = scroller.current;
        const follow = () => {
            const at = box ? (axis === "x" ? box.scrollLeft : box.scrollTop) : 0;
            for (const pane of panes) {
                if (!pane.current) continue;
                if (axis === "x") pane.current.scrollLeft = at;
                else pane.current.scrollTop = at;
            }
            if (cutRef.current) {
                const cut: Array<number | string> = [];
                for (let i = 0; i < count; i++) {
                    const [lo, hi] = [centerOf(i) - textSize / 2, centerOf(i) + textSize / 2];
                    if ((lo < at && hi > at) || (lo < at + view && hi > at + view)) cut.push(i);
                }
                for (const { id, at: middle, size } of marks) {
                    const [lo, hi] = [middle - size / 2, middle + size / 2];
                    if ((lo < at && hi > at) || (lo < at + view && hi > at + view)) cut.push(id);
                }
                cutRef.current.textContent = cutRuleOf(context.id, "data-cell", cut);
            }
            setPage(Math.floor(at / half));
        };
        follow();
        box?.addEventListener("scroll", follow, { passive: true });
        return () => box?.removeEventListener("scroll", follow);
    });
    const from = page * half - view;
    const to = page * half + view * 2.5;
    const shown = Array.from({ length: count }, (_, i) => i).filter((i) => centerOf(i) + step / 2 >= from && centerOf(i) - step / 2 <= to);
    return { shown, cutStyle: <style ref={cutRef} /> };
}

/** 縦棒の下に置く、項目ごとの表。系列が行、カテゴリが列 */
export function ItemRowsTable(props: {
    context: TableContext;
    model: LegendTableModel;
    lines: TableLine[];
    layout: ItemRowsLayout;
    geometry: ItemGeometry;
    scroller: React.RefObject<HTMLElement>;
    width: number;
    top: number;
    /** 値の列をカテゴリごとでなく、期間やまとめの値にするとき。見出しの行を上に固定する */
    columns?: TableColumns;
}) {
    const { context, model, lines, layout, width, columns } = props;
    // 期間やまとめの列は、描く範囲の中に全部入っている（スクロールしない）
    const geometry: ItemGeometry = columns ? { ...props.geometry, centerOf: (i) => columns.centers[i], step: layout.cellWidth, count: columns.centers.length } : props.geometry;
    const textAt = (line: TableLine, i: number) => (columns ? columns.textAt(line, i) : line.cellAt(i));
    const { rowHeight } = context.metrics;
    const bodyPane = React.useRef<HTMLDivElement>(null);
    const totalPane = React.useRef<HTMLDivElement>(null);
    const levelPane = React.useRef<HTMLDivElement>(null);
    const levels = layout.levels.map((level) => ({ ...level, boxes: runBoxesOf(level.key, level.runs, geometry) }));
    const levelFont = { ...context.metrics.font, bold: true };
    const marks = levels.flatMap(({ boxes, texts }) => boxes.map(({ id, at, index }) => ({ id, at, size: measureTextWidth(texts[index], levelFont) })));
    const { shown, cutStyle } = useFollowScroll(context, props.scroller, [bodyPane, totalPane, levelPane], "x", geometry, layout.cellWidth - CELL_PAD * 2, marks);
    const nameLeft = geometry.start - layout.nameWidth;
    const nameOf = (line: TableLine, y: number) => (
        <g key={line.key} className={rowClass(context, line)} {...hitProps(context, line)} {...optionProps(context, line, line.name)}>
            <Hit y={y} width={layout.nameWidth} height={rowHeight} color={context.color} />
            <NameText context={context} line={line} x={0} y={y + rowHeight / 2} width={layout.nameWidth} short={layout.shortNames} />
        </g>
    );
    const cellsOf = (line: TableLine, y: number) => (
        <g key={line.key} className={rowClass(context, line)} {...hitProps(context, line)}>
            <Hit y={y} width={geometry.content} height={rowHeight} color={context.color} />
            {shown.map((i) => {
                // 棒の真ん中に置く。桁をそろえて読めるよう、いちばん広い値の幅の中で右にそろえる
                const right = geometry.centerOf(i) + layout.cellWidth / 2 - CELL_PAD;
                return <CellText key={i} index={i} context={context} text={textAt(line, i)} x={right} y={y + rowHeight / 2} strong={isStrong(line)} />;
            })}
        </g>
    );
    const contentHeight = lines.length * rowHeight;
    const bodyTop = columns ? rowHeight : 0;
    const totalTop = bodyTop + layout.bodyHeight;
    const levelTop = totalTop + (model.total ? rowHeight : 0);
    const levelHeight = levels.length * rowHeight;
    const right = geometry.start + geometry.view;
    return (
        <div className="unit-bar-table" data-table={context.id} style={absolute(0, props.top, width, layout.height)} role="group" aria-label="凡例の表">
            {cutStyle}
            {columns && (
                <svg width={geometry.view} height={rowHeight} style={absolute(geometry.start, 0, geometry.view, rowHeight)} role="group" aria-label="列の見出し">
                    {columns.heads.map((head, k) => (
                        <CellText key={k} context={context} text={head} x={columns.centers[k] + (columns.headAnchor === "end" ? columns.cellWidth / 2 - CELL_PAD : 0)} y={rowHeight / 2} strong anchor={columns.headAnchor} />
                    ))}
                </svg>
            )}
            <div className={TABLE_SCROLL_CLASS} style={{ ...absolute(0, bodyTop, width, layout.bodyHeight), overflowX: "hidden", overflowY: layout.scrolls ? "auto" : "hidden", scrollSnapType: "y mandatory" }}>
                {layout.scrolls && <RowSnapMarks count={lines.length} size={rowHeight} />}
                <div style={{ position: "relative", height: contentHeight }}>
                    <svg width={layout.nameWidth} height={contentHeight} style={absolute(nameLeft, 0, layout.nameWidth, contentHeight)} role="listbox" aria-multiselectable={true} aria-label="凡例の項目">
                        {lines.map((line, k) => nameOf(line, k * rowHeight))}
                    </svg>
                    <div ref={bodyPane} style={{ ...absolute(geometry.start, 0, geometry.view, contentHeight), overflow: "hidden" }}>
                        <svg width={geometry.content} height={contentHeight} style={{ display: "block" }} role="group" aria-label="項目ごとの値">
                            {lines.map((line, k) => cellsOf(line, k * rowHeight))}
                        </svg>
                    </div>
                </div>
            </div>
            <svg width={width} height={layout.height} style={{ ...absolute(0, 0, width, layout.height), pointerEvents: "none" }} aria-hidden={true}>
                <Rule x1={nameLeft} x2={right} y={columns ? bodyTop - 0.5 : 0.5} color={context.color} />
                {model.total && <Rule x1={nameLeft} x2={right} y={totalTop + 0.5} color={context.color} />}
            </svg>
            {model.total && (
                <>
                    <svg width={layout.nameWidth} height={rowHeight} style={absolute(nameLeft, totalTop, layout.nameWidth, rowHeight)} role="group" aria-label="合計の行">
                        {nameOf(model.total, 0)}
                    </svg>
                    <div ref={totalPane} style={{ ...absolute(geometry.start, totalTop, geometry.view, rowHeight), overflow: "hidden" }}>
                        <svg width={geometry.content} height={rowHeight} style={{ display: "block" }} role="group" aria-label="項目ごとの合計">
                            {cellsOf(model.total, 0)}
                        </svg>
                    </div>
                </>
            )}
            {levels.length > 0 && (
                <>
                    <svg width={layout.nameWidth} height={levelHeight} style={absolute(nameLeft, levelTop, layout.nameWidth, levelHeight)} role="group" aria-label="階層の合計の行">
                        {levels.map((level, k) => (
                            // 元の名前のツールチップが、ほかの行に出ないよう、行ごとに囲む
                            <g key={level.key}>
                                <NameText context={context} line={{ kind: "total", name: level.name, short: level.short }} x={0} y={(k + 0.5) * rowHeight} width={layout.nameWidth} short={layout.shortNames} />
                            </g>
                        ))}
                    </svg>
                    <div ref={levelPane} style={{ ...absolute(geometry.start, levelTop, geometry.view, levelHeight), overflow: "hidden" }}>
                        <svg width={geometry.content} height={levelHeight} style={{ display: "block" }} role="group" aria-label="階層ごとの合計">
                            {levels.map((level, k) => (
                                <g key={level.key}>
                                    {level.boxes.map((box) => (
                                        <React.Fragment key={box.id}>
                                            <Rule x1={box.from + RUN_INSET} x2={box.to - RUN_INSET} y={k * rowHeight + 0.5} color={context.color} />
                                            <CellText index={box.id} context={context} text={level.texts[box.index]} x={box.at} y={(k + 0.5) * rowHeight} strong anchor="middle" />
                                        </React.Fragment>
                                    ))}
                                </g>
                            ))}
                        </svg>
                    </div>
                </>
            )}
            {layout.scrolls && <Caption context={context} count={lines.length} visible={layout.visible} left={nameLeft} top={levelTop + levelHeight} width={right - nameLeft} />}
        </div>
    );
}

/** 横棒の右に置く、項目ごとの表。系列が列、カテゴリが行。右の合計の列と、見出しは固定する */
export function ItemColumnsTable(props: {
    context: TableContext;
    model: LegendTableModel;
    layout: ItemColumnsLayout;
    geometry: ItemGeometry;
    scroller: React.RefObject<HTMLElement>;
    left: number;
    top: number;
}) {
    const { context, model, layout, geometry } = props;
    const { rowHeight, font, glyphWidth } = context.metrics;
    const bold = { ...font, bold: true };
    const headPane = React.useRef<HTMLDivElement>(null);
    const bodyPane = React.useRef<HTMLDivElement>(null);
    const fixedPane = React.useRef<HTMLDivElement>(null);
    const levels = [...layout.series, ...layout.fixed].flatMap((group) => (group.runs ? runBoxesOf(group.key, group.runs, geometry) : []));
    const { shown, cutStyle } = useFollowScroll(
        context,
        props.scroller,
        [bodyPane, fixedPane],
        "y",
        geometry,
        font.size,
        levels.map(({ id, at }) => ({ id, at, size: font.size }))
    );
    const cutColumnsRef = React.useRef<HTMLStyleElement>(null);
    /** 上の段の見出しと、それが続く列の範囲 */
    const bands: Array<ColumnBand & { left: number; right: number }> = [];
    for (const { band, left, width } of layout.series) {
        if (!band) continue;
        const last = bands[bands.length - 1];
        if (last?.key === band.key) last.right = left + width;
        else bands.push({ ...band, left: left + CELL_PAD, right: left + width });
    }
    /** 見出しを値の横のスクロールに合わせ、端で切れた系列の列を隠す */
    const followColumns = (box: HTMLElement) => {
        if (headPane.current) headPane.current.scrollLeft = box.scrollLeft;
        // まとまりの名前は、見えている部分の真ん中に置く（まとまりが広くても、どの比較の値かを読める）
        headPane.current?.querySelectorAll<SVGTextElement>("[data-band] text").forEach((text) => {
            const band = bands[Number(text.closest<SVGElement>("[data-band]")!.dataset.band)];
            const [lo, hi] = [Math.max(band.left, box.scrollLeft), Math.min(band.right, box.scrollLeft + layout.bodyWidth)];
            text.setAttribute("x", String((lo + hi) / 2));
            text.style.visibility = hi - lo < measureTextWidth(text.textContent ?? "", bold) ? "hidden" : "";
        });
        if (!cutColumnsRef.current) return;
        const cut = layout.series.map((_, k) => k).filter((k) => {
            const lo = layout.series[k].left - box.scrollLeft;
            const hi = lo + layout.series[k].width;
            return (lo < -1 && hi > 0) || (lo < layout.bodyWidth && hi > layout.bodyWidth + 1);
        });
        cutColumnsRef.current.textContent = cutRuleOf(context.id, "data-column", cut);
    };
    const columnsBox = React.useRef<HTMLDivElement>(null);
    React.useLayoutEffect(() => {
        if (columnsBox.current) followColumns(columnsBox.current);
    });
    const contentWidth = maxOf(layout.series.map((group) => group.left + group.width));
    const headHeight = layout.tiers * rowHeight;
    const headTop = geometry.start - headHeight;
    const footHeight = model.footName ? rowHeight : 0;
    const fixedLeft = layout.leadWidth + layout.bodyWidth;
    /** 上の階層の境目。いちばん棒に近い階層の、2 つ目からの始まり */
    const nearest = [...layout.series, ...layout.fixed].find((group) => group.runs);
    /** group の列に引く境目の線。上の階層の列には、その階層の境目だけを引く（値に線を重ねない） */
    const bordersOf = (group: PlacedGroup) => {
        const runs = group.runs ?? nearest?.runs;
        if (!runs) return null;
        return runBoxesOf(group.key, runs, geometry)
            .slice(1)
            .map(({ id, from }) => <Rule key={id} x1={group.left} x2={group.left + group.width} y={from} color={context.color} />);
    };
    const cellRight = (group: PlacedGroup, c: number) => group.left + group.width - (group.cells.length - 1 - c) * group.cellWidth - CELL_PAD;
    const headOf = (group: PlacedGroup) => {
        const { head, cells } = group;
        const several = cells.length > 1;
        const start = group.left + (several ? COLUMN_GROUP_GAP : 0);
        const width = group.width - (several ? COLUMN_GROUP_GAP : 0);
        // 値が 1 列なら、名前を値のすぐ上の段に置く
        const y = several ? rowHeight / 2 : headHeight - rowHeight / 2;
        const lead = head?.entry ? glyphWidth : 0;
        const strong = group.strong || several;
        const text = context.truncate(shownNameOf(group, layout.shortNames), width - lead - CELL_PAD * 2, strong ? bold : font);
        const slack = Math.max(0, width - lead - CELL_PAD * 2 - measureTextWidth(text, strong ? bold : font));
        const x = start + CELL_PAD + (several ? slack / 2 : slack);
        const name = (
            <>
                <Hit x={start} y={y - rowHeight / 2} width={width} height={rowHeight} color={context.color} />
                {head?.entry && context.glyph(head, x, y)}
                <CellText context={context} text={text} x={x + lead} y={y} strong={strong} anchor="start" />
                {text !== group.name && <title>{group.name}</title>}
            </>
        );
        return (
            <React.Fragment key={group.key}>
                {head ? (
                    <g className={rowClass(context, head)} {...hitProps(context, head)} {...optionProps(context, head, head.name)}>
                        {name}
                    </g>
                ) : (
                    <g aria-label={group.name}>{name}</g>
                )}
                {several && <Rule x1={start} x2={start + width} y={rowHeight + 0.5} color={context.color} />}
                {several && cells.map((cell, c) => subHeadOf(group, cell, c))}
            </React.Fragment>
        );
    };
    const bandOf = (band: (typeof bands)[number], k: number) => {
        const line = band.layerLine;
        const width = band.right - band.left;
        return (
            <g key={band.key} data-band={k} {...(line ? { className: rowClass(context, line), ...hitProps(context, line), ...optionProps(context, line, band.name) } : { "aria-label": band.name })}>
                <Hit x={band.left} y={0} width={width} height={rowHeight} color={context.color} />
                <CellText context={context} text={context.truncate(shownNameOf(band, layout.shortNames), Math.min(width, layout.bodyWidth) - CELL_PAD, bold)} x={(band.left + band.right) / 2} y={rowHeight / 2} strong anchor="middle" />
                <Rule x1={band.left} x2={band.right} y={rowHeight + 0.5} color={context.color} />
            </g>
        );
    };
    const subHeadOf = (group: PlacedGroup, cell: ColumnCell, c: number) => {
        const right = cellRight(group, c);
        const text = context.truncate(shownNameOf(cell, layout.shortNames), group.cellWidth - CELL_PAD, font);
        const line = cell.layerLine;
        return (
            <g key={c} {...(line ? { className: rowClass(context, line), ...hitProps(context, line), ...optionProps(context, line, `${group.name} ${cell.name}`) } : { "aria-label": `${group.name} ${cell.name}` })}>
                <Hit x={right + CELL_PAD - group.cellWidth} y={rowHeight + 1} width={group.cellWidth} height={rowHeight - 1} color={context.color} />
                <CellText context={context} text={text} x={right} y={rowHeight * 1.5} soft={cell.soft} />
                {text !== cell.name && <title>{cell.name}</title>}
            </g>
        );
    };
    const cellsOf = (group: PlacedGroup) => {
        const boxes = group.runs ? runBoxesOf(group.key, group.runs, geometry) : null;
        return group.cells.map((cell, c) => {
            const x = cellRight(group, c);
            const common = { context, x, strong: group.strong, soft: cell.soft };
            return (
                <g key={c} {...(cell.line ? { className: rowClass(context, cell.line), ...hitProps(context, cell.line) } : {})}>
                    {cell.line && <Hit x={x + CELL_PAD - group.cellWidth} y={0} width={group.cellWidth} height={geometry.content} color={context.color} />}
                    {boxes
                        ? boxes.map((box) => <CellText key={box.id} {...common} index={box.id} text={cell.textAt(box.index)} y={box.at} />)
                        : shown.map((i) => <CellText key={i} {...common} index={i} text={cell.textAt(i)} y={geometry.centerOf(i)} />)}
                </g>
            );
        });
    };
    const footOf = (group: PlacedGroup) =>
        group.cells.map((cell, c) => <CellText key={c} context={context} text={cell.foot} x={cellRight(group, c)} y={rowHeight / 2} strong soft={cell.soft} />);
    /** data-column の番号で、端で切れた列を隠す */
    const columnsOf = (draw: (group: PlacedGroup) => React.ReactNode) =>
        layout.series.map((group, k) => (
            <g key={group.key} data-column={k}>
                {draw(group)}
            </g>
        ));
    return (
        <div
            className="unit-bar-table"
            data-table={context.id}
            style={absolute(props.left, props.top, layout.width, geometry.start + geometry.view + layout.footHeight)}
            role="group"
            aria-label="凡例の表"
            // 表の上でホイールを回しても、棒と一緒に動かす
            onWheel={(e) => {
                if (e.deltaY && !e.shiftKey && props.scroller.current) props.scroller.current.scrollTop += e.deltaY;
            }}
        >
            {cutStyle}
            <style ref={cutColumnsRef} />
            {layout.scrolls && <Caption context={context} count={layout.series.length} visible={layout.visible} unit={layout.unit} left={layout.leadWidth} top={headTop - rowHeight} width={layout.width - layout.leadWidth} />}
            <div ref={headPane} style={{ ...absolute(layout.leadWidth, headTop, layout.bodyWidth, headHeight), overflow: "hidden" }}>
                <svg width={contentWidth} height={headHeight} style={{ display: "block" }} role="listbox" aria-multiselectable={true} aria-label="凡例の項目">
                    {bands.map(bandOf)}
                    {columnsOf(headOf)}
                </svg>
            </div>
            <div
                // 並べ方を変えたら、横のスクロールを先頭に戻す
                key={model.byLayer ? "layer" : "series"}
                className={TABLE_SCROLL_CLASS}
                style={{ ...absolute(layout.leadWidth, geometry.start, layout.bodyWidth, geometry.view + layout.footHeight), overflowX: layout.scrolls ? "auto" : "hidden", overflowY: "hidden", scrollSnapType: "x mandatory" }}
                ref={columnsBox}
                onScroll={(e) => followColumns(e.currentTarget)}
            >
                {layout.scrolls && layout.series.map((group) => <SnapMark key={group.key} style={absolute(group.left, 0, group.width, 1)} />)}
                <div ref={bodyPane} style={{ width: contentWidth, height: geometry.view, overflow: "hidden" }}>
                    <svg width={contentWidth} height={geometry.content} style={{ display: "block" }} role="group" aria-label="項目ごとの値">
                        {columnsOf(cellsOf)}
                        {layout.series.map((group) => (
                            <g key={group.key}>{bordersOf(group)}</g>
                        ))}
                    </svg>
                </div>
                {model.footName && (
                    <svg width={contentWidth} height={footHeight} style={{ display: "block" }} role="group" aria-label={model.footName}>
                        {columnsOf(footOf)}
                    </svg>
                )}
            </div>
            {layout.fixed.length > 0 && (
                <>
                    <svg width={layout.fixedWidth} height={headHeight} style={absolute(fixedLeft, headTop, layout.fixedWidth, headHeight)} role="group" aria-label="合計の列">
                        {layout.fixed.map(headOf)}
                    </svg>
                    <div ref={fixedPane} style={{ ...absolute(fixedLeft, geometry.start, layout.fixedWidth, geometry.view), overflow: "hidden" }}>
                        <svg width={layout.fixedWidth} height={geometry.content} style={{ display: "block" }} role="group" aria-label="項目ごとの合計">
                            {layout.fixed.map((group) => (
                                <g key={group.key}>
                                    {cellsOf(group)}
                                    {bordersOf(group)}
                                </g>
                            ))}
                        </svg>
                    </div>
                    {model.footName && (
                        <svg width={layout.fixedWidth} height={footHeight} style={absolute(fixedLeft, geometry.start + geometry.view, layout.fixedWidth, footHeight)} role="group" aria-label={model.footName}>
                            {layout.fixed.map((group) => (
                                <g key={group.key}>{footOf(group)}</g>
                            ))}
                        </svg>
                    )}
                </>
            )}
            <svg width={layout.width} height={geometry.start + geometry.view + footHeight} style={{ ...absolute(0, 0, layout.width, geometry.start + geometry.view + footHeight), pointerEvents: "none" }} aria-hidden={true}>
                <Rule x1={layout.leadWidth} x2={layout.width} y={geometry.start - 0.5} color={context.color} />
                {model.footName && (
                    <>
                        <Rule x1={0} x2={layout.width} y={geometry.start + geometry.view + 0.5} color={context.color} />
                        <CellText context={context} text={model.footName} x={CELL_PAD} y={geometry.start + geometry.view + rowHeight / 2} strong anchor="start" />
                    </>
                )}
            </svg>
        </div>
    );
}
