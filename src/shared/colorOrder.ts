import powerbi from "powerbi-visuals-api";

/**
 * 項目（凡例）ごとのテーマの色を、絞り込まれても変えないための記録。Desktop は更新のたびに、getColor を呼んだ順に
 * テーマの色を割り当て直す。1 つの項目だけに絞り込まれると、その項目が 1 番目の色になる（標準のグラフは元の色のまま）。
 * 前に表示した項目の順を覚えておき、いま無い項目の分も先に getColor を呼ぶ。色そのものは覚えないので、テーマの変更に従う。
 * ビジュアルのインスタンスごとに 1 つ作る。元の順が分からないときは、残った項目が 1 番目の色になる：絞り込まれた状態で
 * 最初に表示したとき（標準と同じ）と、絞り込まれたままページを移動して戻ったとき（標準は元の色のまま）。
 * ページを移動すると iframe も host.instanceId も新しくなり、モジュールの変数にも記録は残らない（Desktop 2.161.732.0 で測定）
 */
export class ColorOrder {
    private field: string | undefined;
    private keys: string[] = [];

    /** field は項目の列（変わったら覚え直す）、keys はいま表示する項目。データの順で渡す */
    public assign(palette: Pick<powerbi.extensibility.IColorPalette, "getColor">, field: string | undefined, keys: string[]): Map<string, string> {
        const now = new Set(keys);
        // 覚えた項目がすべてあるときは、いまの順を使う（絞り込みが解除された・項目が増えた・並びが変わった）
        const whole = field !== this.field || this.keys.every((key) => now.has(key));
        this.keys = [...new Set(whole ? keys : [...this.keys, ...keys])];
        this.field = field;
        return new Map(this.keys.map((key) => [key, palette.getColor(key).value]));
    }
}
