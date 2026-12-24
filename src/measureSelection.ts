"use strict";

/**
 * カテゴリも凡例の値も持たない選択（メジャーだけ）を、ビジュアルの中だけで持つ。
 *
 * 値が 2 つ以上のグラフの凡例・リボン、折れ線の凡例、カテゴリの無いグラフの棒は、メジャーだけの選択 ID になる。
 * これを selectionManager.select に渡すと、Power BI Desktop が「レポートのレンダリング中にエラーが発生しました」を出す
 * （matrix で受けるビジュアルで、行の節点をたどれずに落ちる。2026-12-24、Desktop 2.161.732.0）。
 * 標準の集合縦棒は、値の凡例を押すと自分のほかの系列を薄くするだけで、ほかのビジュアルには何も送らない。それに合わせる
 */
import powerbi from "powerbi-visuals-api";
import { selectionLookup } from "./shared/selectionLookup";

import ISelectionId = powerbi.visuals.ISelectionId;

/** 行も凡例の値も指さない ID（メジャーだけ、または空）か。selector に identity が 1 つも無い */
export function isMeasureOnly(id: ISelectionId): boolean {
    const selector = id.getSelector?.() as { data?: unknown[]; id?: unknown } | null | undefined;
    return !!selector && !selector.data?.length && selector.id === undefined;
}

/**
 * 押したあとの、メジャーだけの選択。Ctrl なら足し引き、そうでなければ押したものだけにする
 * （ほかに何も選んでいないときに同じものをもう一度押すと外す）
 * @param othersPicked カテゴリや凡例の値のある選択がほかにあるか
 */
export function nextMeasureSelection(current: readonly ISelectionId[], ids: readonly ISelectionId[], multi: boolean, othersPicked: boolean): ISelectionId[] {
    const inCurrent = selectionLookup(current);
    const inIds = selectionLookup(ids);
    const allPicked = ids.every((id) => inCurrent(id));
    if (multi) return allPicked ? current.filter((id) => !inIds(id)) : [...current, ...ids.filter((id) => !inCurrent(id))];
    return allPicked && !othersPicked && current.length === ids.length ? [] : [...ids];
}
