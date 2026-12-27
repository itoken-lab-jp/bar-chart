import * as React from "react";

/** 図形の外側だけを残すための、描く範囲より十分に大きい四角 */
const EVERYWHERE = "M-1e5,-1e5H1e5V1e5H-1e5Z";

/**
 * 奥に描く図形（children）を、手前に重ねる図形（shapes）の形で切り抜く。半透明の棒どうしを重ねても、重なった所が濃くならない。
 * 背景の色と混ぜた色で塗る方法と違い、背景の色を知らなくてよいので、ビジュアルの背景が透明でも見た目が変わらない。
 * shapes の 1 つは path の d。複数の図形を 1 つの d につなぐときは、互いに重ならないものだけにする（重なった所は抜けない）。
 * mask は棒が多いと描画が 10 倍ほど遅くなるので、clipPath で抜く。切り抜いた所のマウスは奥に届かず、手前の図形が受ける
 */
export function cutBehind(clipId: string, shapes: readonly string[], children: React.ReactNode): React.ReactNode {
    return shapes.reduce<React.ReactNode>(
        (inner, d, i) => (
            <>
                <clipPath id={`${clipId}-${i}`}>
                    <path d={`${EVERYWHERE}${d}`} clipRule="evenodd" />
                </clipPath>
                <g clipPath={`url(#${clipId}-${i})`}>{inner}</g>
            </>
        ),
        children
    );
}
