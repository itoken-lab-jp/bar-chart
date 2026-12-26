"use strict";

/**
 * ドラッグの期間選択。プロットの上をカテゴリの軸の向きにドラッグすると、範囲に掛かったカテゴリをまとめて選択する。
 *
 * - 範囲はカテゴリの幅に合わせて広げて描画する（離したときに選択されるカテゴリが、ドラッグ中に見える）
 * - クリックと区別するため、少し動かしただけ・1 つのカテゴリの中で動かしただけでは始めない。始めたら 1 つに戻しても続ける
 * - 修飾キーは標準の範囲選択と同じ。Ctrl（⌘）は選択の切り替え、Shift は追加。離したときに押しているキーで決める
 * - 指でのドラッグは画面のスクロールなので扱わない
 */
import * as React from "react";
import { isClearKey } from "./shared/keyboard";

/** カテゴリ 1 つが軸の向きに占める範囲（プロットの SVG の座標） */
export interface Slot {
    lo: number;
    hi: number;
}

/** 選択のしかた。replace は選び直す、toggle は切り替える（Ctrl）、add は追加する（Shift） */
export type RangeMode = "replace" | "toggle" | "add";

export interface CategoryRange {
    start: number;
    end: number;
}

/** ドラッグとみなす最小の移動量（画面の px） */
const DRAG_THRESHOLD_PX = 5;
/** スクロールする箱の外へドラッグしている間、1 フレーム（60 分の 1 秒）で進める量の上限（px） */
const MAX_SCROLL_STEP_PX = 24;
const FRAME_MS = 1000 / 60;
/** 描画が遅いときに 1 回でまとめて進める上限（フレーム数）。止まっていたあとに一気に飛ばないように */
const MAX_FRAMES_AT_ONCE = 8;

/** a〜b に掛かるカテゴリ（表示の順の番号。end を含む）。無ければ null */
export function rangeAt(slots: readonly Slot[], a: number, b: number): CategoryRange | null {
    const from = Math.min(a, b);
    const to = Math.max(a, b);
    let start = -1;
    let end = -1;
    slots.forEach((slot, i) => {
        if (slot.hi <= from || slot.lo >= to) return;
        if (start < 0) start = i;
        end = i;
    });
    return start < 0 ? null : { start, end };
}

/** ドラッグを始めてよいか。押した所のカテゴリ 1 つの中だけの動きは、クリックのぶれとみなす */
export function startsDrag(slots: readonly Slot[], from: number, range: CategoryRange | null, movedPx: number): boolean {
    if (!range || movedPx < DRAG_THRESHOLD_PX) return false;
    if (range.start !== range.end) return true;
    const slot = slots[range.start];
    return from < slot.lo || from > slot.hi;
}

export function rangeModeOf(e: { ctrlKey: boolean; metaKey: boolean; shiftKey: boolean }): RangeMode {
    return e.ctrlKey || e.metaKey ? "toggle" : e.shiftKey ? "add" : "replace";
}

/**
 * 箱の外へ出た距離から、スクロールの量を決める。箱の中なら 0。elapsed は前の回からの時間（ms）。
 * 棒が多くて描画が遅くても、同じ速さで進むように時間で決める
 */
export function scrollStepOf(position: number, lo: number, hi: number, elapsed = FRAME_MS): number {
    const over = position < lo ? position - lo : position > hi ? position - hi : 0;
    const frames = Math.max(1, Math.min(MAX_FRAMES_AT_ONCE, elapsed / FRAME_MS));
    return Math.sign(over) * Math.round(Math.min(MAX_SCROLL_STEP_PX, Math.ceil(Math.abs(over) / 4)) * frames);
}

export interface RangeDragProps {
    /** プロットを描画する SVG。ここで押したドラッグを受ける */
    svgRef: React.RefObject<SVGSVGElement>;
    /** カテゴリの軸の向き（縦棒は x、横棒は y） */
    axis: "x" | "y";
    slots: readonly Slot[];
    /** ドラッグを始められる範囲（軸の向き） */
    along: readonly [number, number];
    /** 範囲の帯を描画する範囲（値の軸の向き） */
    cross: readonly [number, number];
    color: string;
    highContrast: boolean;
    /** 変わったらドラッグを取り消す（ドラッグ中にデータが入れ替わると、カテゴリの番号が変わる） */
    stamp: unknown;
    onStart: () => void;
    /** 離した。カテゴリに掛からなければ range は null */
    onRange: (range: CategoryRange | null, mode: RangeMode) => void;
    /** ドラッグのあとに、選択を外すキー（Ctrl+Shift+C）を押した */
    onClear: () => void;
}

export const RangeDrag: React.FC<RangeDragProps> = (props) => {
    const [range, setRange] = React.useState<CategoryRange | null>(null);
    const latest = React.useRef(props);
    latest.current = props;
    const cancel = React.useRef<() => void>(() => {});

    React.useEffect(() => {
        const svg = props.svgRef.current;
        if (!svg) return undefined;
        /** 押している間の状態。from は押した所（SVG の座標。スクロールしても動かない）、x・y は今の位置（画面の座標） */
        let press: { id: number; from: number; downAt: number; x: number; y: number; phase: "pressed" | "dragging" | "cancelled" } | null = null;
        let frame = 0;
        let scrolledAt = 0;

        const clientOf = (e: { x: number; y: number }) => (latest.current.axis === "x" ? e.x : e.y);
        /** 画面の座標 → SVG の座標。レポートの拡大・縮小で SVG の見た目の大きさが変わるので、比で直す */
        const toSvg = (client: number) => {
            const box = svg.getBoundingClientRect();
            const x = latest.current.axis === "x";
            const drawn = x ? box.width : box.height;
            const size = x ? svg.width.baseVal.value : svg.height.baseVal.value;
            return (client - (x ? box.left : box.top)) * (drawn > 0 ? size / drawn : 1);
        };
        const currentRange = () => (press ? rangeAt(latest.current.slots, press.from, toSvg(clientOf(press))) : null);

        const refresh = () => {
            if (press?.phase !== "dragging") return;
            const next = currentRange();
            setRange((old) => (old?.start === next?.start && old?.end === next?.end ? old : next));
        };

        /** スクロールする箱の外へドラッグしている間、その向きにスクロールする */
        const autoScroll = (now: number) => {
            frame = 0;
            const elapsed = now - scrolledAt;
            scrolledAt = now;
            if (press?.phase !== "dragging") return;
            const box = svg.parentElement;
            const x = latest.current.axis === "x";
            if (box && (x ? box.scrollWidth > box.clientWidth : box.scrollHeight > box.clientHeight)) {
                const rect = box.getBoundingClientRect();
                const move = scrollStepOf(clientOf(press), x ? rect.left : rect.top, x ? rect.right : rect.bottom, elapsed);
                if (move) {
                    if (x) box.scrollLeft += move;
                    else box.scrollTop += move;
                    refresh();
                }
            }
            frame = requestAnimationFrame(autoScroll);
        };

        const finish = () => {
            press = null;
            if (frame) cancelAnimationFrame(frame);
            frame = 0;
            setRange(null);
            window.removeEventListener("pointermove", onMove);
            window.removeEventListener("pointerup", onUp);
            window.removeEventListener("pointercancel", onCancel);
            window.removeEventListener("keydown", onKeyDown, true);
            svg.parentElement?.removeEventListener("scroll", refresh);
        };

        const onMove = (e: PointerEvent) => {
            if (!press || e.pointerId !== press.id) return;
            // ビジュアルの外でボタンを離した（離した知らせが届かなかった）
            if (e.buttons === 0) {
                finish();
                return;
            }
            press.x = e.clientX;
            press.y = e.clientY;
            if (press.phase === "pressed" && startsDrag(latest.current.slots, press.from, currentRange(), Math.abs(clientOf(press) - press.downAt))) {
                press.phase = "dragging";
                // ビジュアルの外へ出ても続きを受ける。押したときではなく始めたときに捕まえる（クリックの相手が棒のまま残るように）
                svg.setPointerCapture(press.id);
                latest.current.onStart();
                scrolledAt = performance.now();
                frame = requestAnimationFrame(autoScroll);
            }
            refresh();
        };

        const onUp = (e: PointerEvent) => {
            if (!press || e.pointerId !== press.id) return;
            press.x = e.clientX;
            press.y = e.clientY;
            const { phase } = press;
            const picked = currentRange();
            finish();
            if (phase === "pressed") return;
            // ドラッグのあとに届くクリックは、背景のクリック（選択の解除）になるので止める
            const swallow = (click: Event) => {
                click.preventDefault();
                click.stopPropagation();
            };
            window.addEventListener("click", swallow, { capture: true, once: true });
            setTimeout(() => window.removeEventListener("click", swallow, { capture: true }), 0);
            if (phase !== "dragging") return;
            // 棒の無い所から始めると、フォーカスがグラフに入らず、選択を外すキーが届かない。SVG で受ける
            if (!svg.contains(document.activeElement)) {
                svg.setAttribute("tabindex", "-1");
                svg.style.outline = "none";
                svg.focus({ preventScroll: true });
            }
            latest.current.onRange(picked, rangeModeOf(e));
        };

        const onCancel = (e: PointerEvent) => {
            if (press && e.pointerId === press.id) finish();
        };

        const cancelDrag = () => {
            if (press?.phase !== "dragging") return;
            press.phase = "cancelled";
            setRange(null);
        };

        const onKeyDown = (e: KeyboardEvent) => {
            if (e.key !== "Escape" || press?.phase !== "dragging") return;
            e.preventDefault();
            e.stopPropagation();
            cancelDrag();
        };

        const onDown = (e: PointerEvent) => {
            if (e.button !== 0 || e.pointerType === "touch" || press) return;
            const client = clientOf({ x: e.clientX, y: e.clientY });
            const from = toSvg(client);
            const [lo, hi] = latest.current.along;
            if (from < lo || from > hi) return;
            press = { id: e.pointerId, from, downAt: client, x: e.clientX, y: e.clientY, phase: "pressed" };
            window.addEventListener("pointermove", onMove);
            window.addEventListener("pointerup", onUp);
            window.addEventListener("pointercancel", onCancel);
            window.addEventListener("keydown", onKeyDown, true);
            svg.parentElement?.addEventListener("scroll", refresh);
        };

        /** SVG 自身にフォーカスがあるときだけ（棒やラベルにあるときは、そちらが受ける） */
        const onClearKey = (e: KeyboardEvent) => {
            if (e.target !== svg || !isClearKey(e.key, e.ctrlKey || e.metaKey, e.shiftKey, e.altKey, e.code)) return;
            e.preventDefault();
            if (!e.repeat) latest.current.onClear();
        };

        cancel.current = cancelDrag;
        svg.addEventListener("keydown", onClearKey);
        svg.addEventListener("pointerdown", onDown);
        return () => {
            svg.removeEventListener("pointerdown", onDown);
            svg.removeEventListener("keydown", onClearKey);
            finish();
        };
    }, [props.svgRef]);

    React.useEffect(() => cancel.current(), [props.stamp, props.axis]);

    const first = range ? props.slots[range.start] : undefined;
    const last = range ? props.slots[range.end] : undefined;
    if (!first || !last) return null;
    const lo = Math.max(props.along[0], first.lo);
    const size = Math.max(0, Math.min(props.along[1], last.hi) - lo);
    const [c0, c1] = props.cross;
    const box = props.axis === "x" ? { x: lo, y: c0, width: size, height: c1 - c0 } : { x: c0, y: lo, width: c1 - c0, height: size };
    return (
        <rect
            className="range-drag"
            {...box}
            pointerEvents="none"
            fill={props.color}
            fillOpacity={props.highContrast ? 0.25 : 0.1}
            stroke={props.color}
            strokeOpacity={props.highContrast ? 1 : 0.6}
            strokeWidth={props.highContrast ? 2 : 1}
        />
    );
};
