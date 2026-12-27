"use strict";

import { graphemesOf } from "./shared/text";

/**
 * 先頭が同じ名前（「売上 実績」「売上 予定」）から、共通の先頭を省いた名前（「実績」「予定」）を作る。
 * 狭い列では末尾が「…」で切れるので、先頭が同じだとどれも同じ文字に見える
 */

const wordSegmenter: Intl.Segmenter | null =
    typeof Intl !== "undefined" && typeof Intl.Segmenter === "function" ? new Intl.Segmenter("ja", { granularity: "word" }) : null;

const SEPARATOR = /[\s・_:：/／|｜\-－–—]/u;
const LEADING_SEPARATORS = /^[\s・_:：/／|｜\-－–—]+/u;
const CLOSERS: Record<string, string> = { "（": "）", "(": ")", "［": "］", "[": "]", "【": "】", "「": "」" };

/** 省いてよい位置（単語の境目）。数字や英単語の途中（2024年 と 2025年）では切らない */
function boundariesOf(name: string): Set<number> {
    const cuts = new Set<number>();
    if (wordSegmenter) for (const { index } of wordSegmenter.segment(name)) cuts.add(index);
    for (let i = 1; i < name.length; i++) if (SEPARATOR.test(name[i - 1]) || name[i - 1] in CLOSERS) cuts.add(i);
    return cuts;
}

/** 省いた残りが、1 文字でも名前として読めるか。漢字とかなの 1 文字（売上高の「高」）は読めない */
const readable = (rest: string) => graphemesOf(rest).length > 1 || /^[\p{Script=Latin}\p{N}]$/u.test(rest);

/** 共通の先頭を省いた名前。省ける先頭が無いか、省くと空・同じ名前になるなら null */
export function shortNamesOf(names: string[]): string[] | null {
    if (names.length < 2) return null;
    let common = 0;
    while (names.every((name) => common < name.length && name[common] === names[0][common])) common++;
    const boundaries = names.map(boundariesOf);
    for (let cut = common; cut > 0; cut--) {
        if (!boundaries.every((cuts) => cuts.has(cut))) continue;
        let rests = names.map((name) => name.slice(cut).replace(LEADING_SEPARATORS, "").trim());
        const closer = CLOSERS[names[0][cut - 1]];
        if (closer) {
            // かっこの中だけが違う名前は、かっこも外す。閉じ方がそろわなければ、かっこの前で切る
            if (!rests.every((rest) => rest.indexOf(closer) === rest.length - 1)) continue;
            rests = rests.map((rest) => rest.slice(0, -1).trim());
        } else if (Object.entries(CLOSERS).some(([open, close]) => names[0].slice(0, cut).split(open).length !== names[0].slice(0, cut).split(close).length)) continue;
        if (rests.every(readable) && new Set(rests).size === new Set(names).size) return rests;
    }
    return null;
}
