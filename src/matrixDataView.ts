"use strict";

/**
 * matrix で受けたデータを、categorical と同じ形に詰め替える。
 *
 * 凡例で分けると、categorical では値が凡例の値ごとにしか届かず、率のメジャー（利益 ÷ 売上）を折れ線に入れると
 * 凡例ごとの率を足した値になる。matrix で受けて列の小計を頼むと、Power BI がカテゴリ全体で計算し直した値が届く。
 * 描画・並べ替え・累計などは categorical の形のまま読むので、ここで同じ形に詰め替え、折れ線の値だけ小計の値にする。
 *
 * - 行（カテゴリ）：行の木の葉を 1 行にする。階層は上の段から 1 列ずつ。選択 ID の元になる行の節点は、カテゴリの identity の位置に入れる
 *   （「その他」にまとめたときも、行と一緒に並べ替わる）
 * - 列（凡例）：凡例の値ごとに 1 グループ。グループには列の節点を持たせる
 * - 「折れ線の値」：凡例があれば、列の小計の値を 1 列にする（凡例ごとの値は使わない）。小計が届かなければ凡例ごとの値のまま。
 *   棒が無く折れ線だけなら、凡例ごとの値のまま（凡例の値ごとに線を分ける）
 */
import powerbi from "powerbi-visuals-api";
import { ROW_LIMIT, SERIES_LIMIT } from "./shared/warnings";
import { numberOf } from "./shared/dataValue";

import DataView = powerbi.DataView;
import DataViewCategorical = powerbi.DataViewCategorical;
import DataViewCategoryColumn = powerbi.DataViewCategoryColumn;
import DataViewHierarchyLevel = powerbi.DataViewHierarchyLevel;
import DataViewMatrixNode = powerbi.DataViewMatrixNode;
import DataViewMetadataColumn = powerbi.DataViewMetadataColumn;
import DataViewValueColumn = powerbi.DataViewValueColumn;
import DataViewValueColumnGroup = powerbi.DataViewValueColumnGroup;
import DataViewValueColumns = powerbi.DataViewValueColumns;
import CustomVisualOpaqueIdentity = powerbi.visuals.CustomVisualOpaqueIdentity;
import ISelectionIdBuilder = powerbi.visuals.ISelectionIdBuilder;
import PrimitiveValue = powerbi.PrimitiveValue;

/** 詰め替えた categorical に付ける、matrix の段（選択 ID を作るのに使う） */
const MATRIX_LEVELS = Symbol("matrixLevels");
/** 詰め替えたグループに付ける、列の節点 */
const MATRIX_NODE = Symbol("matrixNode");
/**
 * 行の節点から、上の段からの道。行の葉はその段の値（四半期 = Q2）しか持たず、葉だけで選択 ID を作ると
 * 別の年の Q2 まで選ばれる（2026-10-03、Desktop）。上の段から順に withMatrixNode を重ねる
 */
const ROW_PATHS = new WeakMap<DataViewMatrixNode, DataViewMatrixNode[]>();

interface MatrixLevels {
    rows: DataViewHierarchyLevel[];
    columns: DataViewHierarchyLevel[];
}
/** 凡例があるときの、「値」のメジャーの凡例をまとめた全体の値（列の小計）。メジャーの queryName ごと */
const WHOLE_MEASURES = Symbol("wholeMeasures");
/** 凡例もカテゴリもまとめた全体の値（行の総計と列の小計が交わるセル）。メジャーの queryName ごと */
const GRAND_WHOLES = Symbol("grandWholes");
/** 列（凡例の値 × メジャー）の、カテゴリをまとめた全体の値 */
const COLUMN_WHOLE = Symbol("columnWhole");
/** 列（凡例の値 × メジャー）の、上の階層の値ごとの小計。行の総計と一緒に、展開した階層の段ごとに届く */
const LEVEL_WHOLE = Symbol("levelWhole");
/** 凡例をまとめた、上の階層の値ごとの小計（行の小計と列の小計が交わるセル）。メジャーの queryName ごと */
const GRAND_LEVEL_WHOLES = Symbol("grandLevelWholes");
/** 行 row の、上から depth 段目（0 から）の階層の値でまとめた小計。届いていなければ undefined */
export type LevelWhole = (row: number, depth: number) => number | null | undefined;
type MatrixCategorical = DataViewCategorical & {
    [GRAND_LEVEL_WHOLES]?: Map<string, LevelWhole>;
    [MATRIX_LEVELS]?: MatrixLevels;
    [WHOLE_MEASURES]?: Map<string, PrimitiveValue[]>;
    [GRAND_WHOLES]?: Map<string, number | null>;
};

/** カテゴリをまとめた全体の値。率・平均・重複を除いた件数は、カテゴリごとの値を足しても全体の値にならない */
export interface ColumnWhole {
    /** Power BI が全体で計算した値（行の総計） */
    value: number | null;
    /** カテゴリごとの値を足すと全体の値になるか */
    additive: boolean;
    /** カテゴリごとの値に負の値があるか */
    negative: boolean;
}

/** a と b が、足した値の大きさ（size）に対する計算の誤差の範囲で同じか */
export const sameAmount = (a: number, b: number, size: number): boolean => Math.abs(a - b) <= Math.max(Math.abs(a), Math.abs(b), size) * 1e-6;

/** 列の全体の値。行の総計が届いていなければ undefined（列を写しても残る） */
export function columnWholeOf(column: DataViewValueColumn | undefined): ColumnWhole | undefined {
    return (column as (DataViewValueColumn & { [COLUMN_WHOLE]?: ColumnWhole }) | undefined)?.[COLUMN_WHOLE];
}

/** 列の、上の階層の値ごとの小計（列を写しても残る） */
export function levelWholeOf(column: DataViewValueColumn | undefined): LevelWhole | undefined {
    return (column as (DataViewValueColumn & { [LEVEL_WHOLE]?: LevelWhole }) | undefined)?.[LEVEL_WHOLE];
}

/** メジャー key の、凡例をまとめた、上の階層の値ごとの小計 */
export function grandLevelWholeOf(categorical: DataViewCategorical | undefined, key: string): LevelWhole | undefined {
    return (categorical as MatrixCategorical | undefined)?.[GRAND_LEVEL_WHOLES]?.get(key);
}

/** メジャー key の、凡例もカテゴリもまとめた全体の値。届いていなければ undefined */
export function grandWholeOf(categorical: DataViewCategorical | undefined, key: string): number | null | undefined {
    return (categorical as MatrixCategorical | undefined)?.[GRAND_WHOLES]?.get(key);
}

/**
 * 凡例があるときの、メジャー key の凡例をまとめた全体の値（行ごと。列の小計）。matrix で届かなかったら undefined。
 * 凡例で分けずに 1 つの棒として積むときに使う（凡例ごとの値を足すと、凡例で絞らないメジャーでは凡例の数だけ重なる）
 */
export function wholeMeasureValuesOf(categorical: DataViewCategorical | undefined, key: string): PrimitiveValue[] | undefined {
    return (categorical as MatrixCategorical | undefined)?.[WHOLE_MEASURES]?.get(key);
}
type MatrixGroup = DataViewValueColumnGroup & { [MATRIX_NODE]?: DataViewMatrixNode };

/** 凡例をまとめた全体の値（列の小計）で受ける役割 */
const WHOLE_ROLES = ["lineMeasure", "categoryLine", "valueLine"];

/** 列の木の葉。凡例の値（無ければ null）、小計か、どのメジャーか */
interface ColumnLeaf {
    series: DataViewMatrixNode | null;
    subtotal: boolean;
    measure: number;
}

function columnLeavesOf(root: DataViewMatrixNode | undefined, hasSeries: boolean): ColumnLeaf[] {
    const leaves: ColumnLeaf[] = [];
    for (const top of root?.children ?? []) {
        if (!hasSeries) {
            leaves.push({ series: null, subtotal: false, measure: top.levelSourceIndex ?? 0 });
            continue;
        }
        const measures = top.children?.length ? top.children : [top];
        for (const measure of measures) {
            leaves.push({ series: top.isSubtotal ? null : top, subtotal: !!top.isSubtotal, measure: measure.levelSourceIndex ?? 0 });
        }
    }
    return leaves;
}

/** 行の木の葉までの道（上の段から順）。小計の行は飛ばす */
function rowPathsOf(root: DataViewMatrixNode | undefined, depth: number): DataViewMatrixNode[][] {
    const paths: DataViewMatrixNode[][] = [];
    const walk = (node: DataViewMatrixNode, path: DataViewMatrixNode[]) => {
        for (const child of node.children ?? []) {
            if (child.isSubtotal) continue;
            const next = [...path, child];
            if (next.length >= depth || !child.children?.length) paths.push(next);
            else walk(child, next);
        }
    };
    if (root) walk(root, []);
    return paths;
}

/** カテゴリが無いときの、値の入った全体の行（根か、その子のうち値を持つもの）。無ければ空 */
function totalRowOf(root: DataViewMatrixNode | undefined): DataViewMatrixNode[][] {
    const node = root?.children?.find((child) => child.values) ?? (root?.values ? root : undefined);
    return node ? [[node]] : [];
}

const isSeriesLevel = (level: DataViewHierarchyLevel | undefined) => !!level?.sources?.some((source) => source.roles?.series);

/** capabilities の行（カテゴリ）と列（凡例）の上限。届いた数がこれに達したら、切られたとみなす */
export { ROW_LIMIT, SERIES_LIMIT };

/**
 * matrix で届いた行（カテゴリ。階層なら葉、比較の列があればカテゴリ × 比較の列の組）と、凡例の値の数。
 * 行を window（続きを読む受け方）にすると、凡例は 60 で切られ、列の小計も届かなくなった（2026-10-07、Desktop）。
 * そこで行も top で受け、上限に達したかをこの数で見る（Power BI は続きがあることを知らせない）
 */
export function receivedCounts(dataView: DataView | undefined): { rows: number; series: number } {
    const matrix = dataView?.matrix;
    if (!matrix) return { rows: dataView?.categorical?.categories?.[0]?.values?.length ?? 0, series: dataView?.categorical?.values?.grouped?.().length ?? 0 };
    const rows = rowPathsOf(matrix.rows?.root, matrix.rows?.levels?.length ?? 0).length;
    const hasSeries = isSeriesLevel(matrix.columns?.levels?.[0]);
    const series = hasSeries ? (matrix.columns?.root?.children ?? []).filter((node) => !node.isSubtotal).length : 0;
    return { rows, series };
}

/**
 * matrix を categorical の形に詰め替えた DataView。categorical で届いたときは、そのまま返す
 */
export function categoricalOf(dataView: DataView | undefined): DataView | undefined {
    const matrix = dataView?.matrix;
    if (!dataView || dataView.categorical || !matrix) return dataView;
    const rowLevels = matrix.rows?.levels ?? [];
    const columnLevels = matrix.columns?.levels ?? [];
    const valueSources = matrix.valueSources ?? [];
    const hasSeries = isSeriesLevel(columnLevels[0]);
    const legendSource = hasSeries ? columnLevels[0].sources[0] : undefined;
    // カテゴリが無ければ、値は全体の 1 行で届く。その 1 行を 1 カテゴリにする（名前は空）
    const paths = rowLevels.length ? rowPathsOf(matrix.rows?.root, rowLevels.length) : totalRowOf(matrix.rows?.root);
    for (const path of paths) path.forEach((node, depth) => ROW_PATHS.set(node, path.slice(0, depth + 1)));
    // どのメジャーの列かは、値のセルの valueSourceIndex で決める（無ければ 0）。同じフィールドを 2 つの欄に入れると、
    // 列の葉の levelSourceIndex は重なった列の後ろの番号になり（1・1・2 など）、葉からは決められない（2026-10-03、Desktop）
    // 行によってはセルが欠けるので、どれかの行で最初に見つかったセルの番号を使う（セルが 1 つも無ければ葉の番号）。
    // 番号が値の列の外なら、その列は使わない
    const cellAt = (k: number) => {
        for (const path of paths) {
            const cell = path[path.length - 1].values?.[k];
            if (cell) return cell;
        }
        return undefined;
    };
    const leaves = columnLeavesOf(matrix.columns?.root, hasSeries).map((leaf, k) => {
        const cell = cellAt(k);
        const measure = cell ? cell.valueSourceIndex ?? 0 : leaf.measure;
        return { ...leaf, measure: measure >= 0 && measure < valueSources.length ? measure : -1 };
    });
    if (!paths.length) {
        const empty = Object.assign([] as DataViewValueColumn[], { grouped: (): DataViewValueColumnGroup[] => [] }) as DataViewValueColumns;
        return { ...dataView, categorical: { categories: [], values: empty } };
    }

    // 全体の値の行（行の総計。書式で頼んだときだけ届く）。カテゴリが無ければ、届いた 1 行が全体の値
    const totalNode = rowLevels.length ? matrix.rows?.root?.children?.find((node) => node.isSubtotal && node.values) : paths[0][0];
    const columnWholeAt = (leafIndex: number, values: PrimitiveValue[]): ColumnWhole | undefined => {
        const cell = totalNode?.values?.[leafIndex];
        if (!cell) return undefined;
        const value = numberOf(cell.value as PrimitiveValue);
        const numbers = values.map(numberOf).filter((v): v is number => v !== null);
        const sum = numbers.reduce((a, b) => a + b, 0);
        const size = numbers.reduce((a, b) => a + Math.abs(b), 0);
        return { value, additive: sameAmount(sum, value ?? 0, size), negative: numbers.some((v) => v < 0) };
    };
    const levelWholeAt = (leafIndex: number): LevelWhole => (row, depth) => {
        const path = paths[row];
        // いちばん下の段は棒そのもの
        if (!path || depth >= path.length - 1) return undefined;
        const cell = path[depth].children?.find((node) => node.isSubtotal && node.values)?.values?.[leafIndex];
        return cell ? numberOf(cell.value as PrimitiveValue) : undefined;
    };
    const valuesAt = (leafIndex: number) => paths.map((path) => path[path.length - 1].values?.[leafIndex]);
    const columnOf = (leafIndex: number, source: DataViewMetadataColumn): DataViewValueColumn => {
        const cells = valuesAt(leafIndex);
        const hasHighlights = cells.some((cell) => cell?.highlight !== undefined);
        const values = cells.map((cell) => (cell?.value ?? null) as PrimitiveValue);
        const whole = columnWholeAt(leafIndex, values);
        return {
            source,
            values,
            ...(whole ? { [COLUMN_WHOLE]: whole } : {}),
            ...(rowLevels.length > 1 ? { [LEVEL_WHOLE]: levelWholeAt(leafIndex) } : {}),
            ...(hasHighlights ? { highlights: cells.map((cell) => (cell?.highlight ?? null) as PrimitiveValue) } : {}),
        };
    };

    // 同じフィールドを 2 つの欄に入れると（「値」と「折れ線の率の分母」など）、matrix では欄ごとに値の列が届く。
    // categorical と同じく、役割を合わせた 1 列にする（2 列のまま足すと、分母や分子が 2 倍になる）
    const keyOf = (source: DataViewMetadataColumn) => source.queryName ?? source.displayName;
    const merged = new Map<string, { source: DataViewMetadataColumn; first: number }>();
    valueSources.forEach((source, m) => {
        const found = merged.get(keyOf(source));
        if (found) found.source = { ...found.source, roles: { ...found.source.roles, ...source.roles } };
        else merged.set(keyOf(source), { source, first: m });
    });
    const isFirst = (measure: number) => !!valueSources[measure] && merged.get(keyOf(valueSources[measure]))?.first === measure;
    const sourceOf = (measure: number) => merged.get(keyOf(valueSources[measure]))!.source;
    // 凡例をまとめたカテゴリ全体の値（列の小計）で受ける役割：「折れ線の値」「X 軸の定数線」「Y 軸の定数線」（凡例ごとに評価すると、先頭の凡例が空白のとき線が消える）
    // 棒が無く、線が 1 本（「折れ線の値」か率の分子が 1 つ）なら、「折れ線の値」は凡例ごとの値で受ける（凡例の値ごとに線を分けて引く。viewModel.ts）
    const hasBars = valueSources.some((source) => source.roles?.measure);
    const lineCount = new Set(valueSources.filter((source) => source.roles?.lineMeasure || source.roles?.lineRatioNumerator).map(keyOf)).size;
    const splitLines = !hasBars && lineCount === 1;
    const wholeRolesOf = (measure: number) =>
        WHOLE_ROLES.filter((role) => sourceOf(measure).roles?.[role] && (!splitLines || role !== "lineMeasure"));
    const isLine = (measure: number) => wholeRolesOf(measure).length > 0;
    const leafList = leaves.map((leaf, k) => ({ leaf, k })).filter(({ leaf }) => isFirst(leaf.measure));
    const subtotalLines = hasSeries ? leafList.filter(({ leaf }) => leaf.subtotal && isLine(leaf.measure)) : [];
    const useSubtotal = subtotalLines.length > 0;
    /** 凡例ごとの列の役割。小計を使うなら「折れ線の値」「X 軸の定数線」の役割を外す（ほかの役割が無ければ列にしない） */
    const seriesSourceOf = (measure: number): DataViewMetadataColumn | null => {
        const source = sourceOf(measure);
        if (!useSubtotal || !isLine(measure)) return source;
        // 小計で受ける役割だけを外す（凡例ごとに受ける「折れ線の値」は残す。同じフィールドを「X 軸の定数線」にも入れたとき）
        const whole = wholeRolesOf(measure);
        const roles = Object.fromEntries(Object.entries(source.roles ?? {}).filter(([role]) => !whole.includes(role)));
        return Object.keys(roles).length ? { ...source, roles } : null;
    };
    const groups: MatrixGroup[] = [];
    if (hasSeries) {
        const seriesNodes = (matrix.columns?.root?.children ?? []).filter((node) => !node.isSubtotal);
        for (const node of seriesNodes) {
            const values = leafList
                .filter(({ leaf }) => leaf.series === node && seriesSourceOf(leaf.measure))
                .map(({ leaf, k }) => columnOf(k, { ...seriesSourceOf(leaf.measure)!, groupName: node.value as PrimitiveValue }));
            groups.push({
                name: node.value as PrimitiveValue,
                identity: node.identity as CustomVisualOpaqueIdentity,
                ...(node.objects ? { objects: node.objects } : {}),
                values,
                [MATRIX_NODE]: node,
            });
        }
        // 「折れ線の値」「X 軸の定数線」はカテゴリ全体の値（列の小計）を 1 列にして、最初のグループに置く（凡例ごとの値が同じときと同じ扱いになる）
        if (groups.length) {
            groups[0].values.push(...subtotalLines.map(({ leaf, k }) => columnOf(k, { ...sourceOf(leaf.measure), roles: Object.fromEntries(wholeRolesOf(leaf.measure).map((role) => [role, true])) })));
        }
    } else {
        groups.push({ values: leafList.map(({ leaf, k }) => columnOf(k, sourceOf(leaf.measure))) } as MatrixGroup);
    }

    const flat = groups.flatMap((group) => group.values);
    const values = Object.assign(flat, {
        grouped: () => groups,
        ...(legendSource ? { source: legendSource } : {}),
    }) as DataViewValueColumns;

    const categories: DataViewCategoryColumn[] = rowLevels.map((level, depth) => {
        const nodes = paths.map((path) => path[Math.min(depth, path.length - 1)]);
        const lowest = depth === rowLevels.length - 1;
        const objects = lowest && nodes.some((node) => node.objects) ? nodes.map((node) => node.objects) : undefined;
        return {
            source: level.sources[0],
            values: nodes.map((node) => node.value as PrimitiveValue),
            // 選択 ID は withMatrixNode で作るので、identity の位置に行の節点を入れて持ち回る
            identity: nodes as unknown as CustomVisualOpaqueIdentity[],
            ...(objects ? { objects: objects as powerbi.DataViewObjects[] } : {}),
        };
    });

    const wholeMeasures = new Map<string, PrimitiveValue[]>();
    const grandWholes = new Map<string, number | null>();
    const grandLevelWholes = new Map<string, LevelWhole>();
    if (hasSeries) {
        for (const { leaf, k } of leafList) {
            const source = sourceOf(leaf.measure);
            if (!leaf.subtotal || !(source.roles?.measure || source.roles?.compare)) continue;
            const column = columnOf(k, source);
            wholeMeasures.set(keyOf(source), column.values);
            if (rowLevels.length > 1) grandLevelWholes.set(keyOf(source), levelWholeAt(k));
            const whole = columnWholeOf(column);
            if (whole) grandWholes.set(keyOf(source), whole.value);
        }
    }
    const categorical: MatrixCategorical = {
        categories,
        values,
        [MATRIX_LEVELS]: { rows: rowLevels, columns: columnLevels },
        ...(wholeMeasures.size ? { [WHOLE_MEASURES]: wholeMeasures } : {}),
        ...(grandWholes.size ? { [GRAND_WHOLES]: grandWholes } : {}),
        ...(grandLevelWholes.size ? { [GRAND_LEVEL_WHOLES]: grandLevelWholes } : {}),
    };
    return { ...dataView, categorical };
}

/** カテゴリを入れずに値だけを入れたときに置く、名前の無いカテゴリの列の印 */
const PLACEHOLDER_CATEGORY = Symbol("placeholderCategory");

/**
 * カテゴリが無く、値が全体の 1 行で届いたなら、名前の無いカテゴリを 1 つ置く（標準と同じく、値ごとの棒を 1 か所に描く）。
 * 選択 ID にはカテゴリを付けない（withCategoryOf がこの列を飛ばす）
 */
export function withPlaceholderCategory(dataView: DataView | undefined): DataView | undefined {
    const categorical = dataView?.categorical;
    if (!dataView || !categorical || categorical.categories?.length) return dataView;
    const rowCount = categorical.values?.[0]?.values?.length ?? 0;
    if (rowCount !== 1) return dataView;
    const column = {
        source: { displayName: "", queryName: "", roles: { category: true } } as DataViewMetadataColumn,
        values: [""],
        [PLACEHOLDER_CATEGORY]: true,
    } as DataViewCategoryColumn;
    // 詰め替えた印（MATRIX_LEVELS）も写る（スプレッドは記号のキーも写す）
    return { ...dataView, categorical: { ...categorical, categories: [column] } };
}

/** withPlaceholderCategory で足した仮のカテゴリの列か */
export const isPlaceholderCategory = (column: DataViewCategoryColumn) => !!(column as DataViewCategoryColumn & { [PLACEHOLDER_CATEGORY]?: boolean })[PLACEHOLDER_CATEGORY];

/** カテゴリ（行）の i 番目を選択 ID に足す。matrix から詰め替えたなら行の節点で、そうでなければ今までどおり */
export function withCategoryOf(builder: ISelectionIdBuilder, categorical: DataViewCategorical, column: DataViewCategoryColumn, i: number): ISelectionIdBuilder {
    if (isPlaceholderCategory(column)) return builder;
    const levels = (categorical as MatrixCategorical)[MATRIX_LEVELS];
    if (!levels) return builder.withCategory(column, i);
    const node = column.identity![i] as unknown as DataViewMatrixNode;
    return (ROW_PATHS.get(node) ?? [node]).reduce((next, step) => next.withMatrixNode(step, levels.rows), builder);
}

/** 系列（凡例の値）を選択 ID に足す。matrix から詰め替えたなら列の節点で、そうでなければ今までどおり */
export function withSeriesOf(builder: ISelectionIdBuilder, categorical: DataViewCategorical, group: DataViewValueColumnGroup): ISelectionIdBuilder {
    const levels = (categorical as MatrixCategorical)[MATRIX_LEVELS];
    const node = (group as MatrixGroup)[MATRIX_NODE];
    if (!levels || !node) return builder.withSeries(categorical.values!, group);
    return builder.withMatrixNode(node, levels.columns);
}
