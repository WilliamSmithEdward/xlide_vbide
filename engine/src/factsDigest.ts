// A digest of the analyzer's cross-module input for one module, in place of its whole text.
//
// The dispatcher reuses a module's last findings when nothing that reaches its analysis has
// moved: the module's own text, the request's shape, and what the REST of the project lends it -
// every procedure signature, type, class member and constant another module makes visible. That
// last part was compared as text, `JSON.stringify` of the whole options object, one string a
// module, built for every module the first time any was asked for after a seed.
//
// The text is the size of the project, and there is one a module, so it grew with the SQUARE of
// the project: 3 MB a module at 60 modules, 12 MB at 240. A database of a few hundred modules
// held gigabytes of it, reached Node's heap limit inside its first pass, and the engine died
// ("Analysis has stopped", #257). Building them cost the same square in time: ten seconds on
// the engine's one thread at 240 modules, again after every save.
//
// A digest holds sixteen characters where the text held megabytes. What makes it cheap to BUILD
// is that the options of two modules are made of the same objects: the analyzer hands every
// module the same symbol records out of one project index, in freshly made arrays. Each record
// is described and hashed once and remembered by identity, so a module's digest is a walk over
// references, not over text.
//
// Sixty-four bits, as two independent 32-bit sums. A collision would replay one stale answer
// until the next edit of that module, and needs two different projects to agree on both sums.

/** One value's digest, remembered for as long as the value itself lives. */
const remembered = new WeakMap<object, string>();

const FNV_PRIME = 0x01000193;

/** Two 32-bit FNV-1a sums over a string, from different offsets, as sixteen hex digits. */
function hashText(text: string, seedA = 0x811c9dc5, seedB = 0x9747b28c): string {
    let a = seedA;
    let b = seedB;
    for (let i = 0; i < text.length; i++) {
        const code = text.charCodeAt(i);
        a = Math.imul(a ^ code, FNV_PRIME);
        b = Math.imul(b ^ (code + i), 0x5bd1e995);
        b ^= b >>> 15;
    }
    return (a >>> 0).toString(16).padStart(8, '0') + (b >>> 0).toString(16).padStart(8, '0');
}

/**
 * WHERE A DECLARATION SITS IN ITS OWN MODULE IS NOT PART OF WHAT IT LENDS ANOTHER.
 *
 * The records the options carry - a type, a visible symbol, a class member's definitions - each
 * hold `nameSpan` and `fullSpan`, offsets into the text of the module that declares them. Those
 * moved on nearly every edit: a line typed near the top of a module shifts every declaration
 * below it, and a form's type spans its whole module, so typing anywhere in one moves it. Every
 * module's digest changed with them, and the pass re-derived the findings of the WHOLE project
 * after an edit to one module: 10.6 s an edit on a 240-module Access database, where the
 * modules' findings were the ones already on screen (measured 2026-12-06, after #276).
 *
 * Left out because they cannot move another module's findings. A finding is a place in the
 * module being analysed, and that module's own text is compared whole beside this digest, so its
 * own spans are covered there; another module's offsets point into a text the analysis is never
 * given. Measured, not assumed: every module of the 2,059 multi-module projects of the analyzer's
 * VBE oracle corpus and project fixtures, analysed fresh with every OTHER module's positions
 * shifted, gave findings identical to the unshifted project, 4,545 modules, 2,323 of them with
 * findings; the same check shifting the analysed module too reports the moved findings. The
 * analyzer's own reuse digest (`moduleSurfaceDigest`) keeps no positions either.
 */
const POSITIONS = new Set(['nameSpan', 'fullSpan', 'doc']);

/**
 * The options object as a string that actually reflects its contents.
 *
 * PLAIN `JSON.stringify` HAS A BLIND SPOT HERE. `projectAnalysisOptionsForModule` returns
 * `projectProcedures` as a `Map`, and `JSON.stringify(new Map([...]))` is `"{}"` - not an error,
 * not a warning, just an empty object where every procedure signature in the project should be.
 * A fingerprint that cannot see the signatures is a fingerprint that cannot notice the one thing
 * it exists to notice.
 *
 * Honest about what that did and did not cause: `test/freshness.mjs` passes with this handling
 * REMOVED, because the other fields of the options object happen to move when a signature does,
 * so the memo still invalidated. It was a blind spot rather than an active defect, and it is
 * closed here because relying on a neighbouring field to notice is not a design.
 *
 * Maps and Sets become their entries. Order is insertion order, which is deterministic for the
 * same project, so equal contents still produce equal strings. Procedure-local variables and
 * constants inside `children` arrays are stripped because no other module can observe them.
 */
function describe(value: unknown): string {
    return (
        JSON.stringify(value, (key, held: unknown) => {
            if (POSITIONS.has(key)) {
                return undefined;
            }
            if (key === 'children' && Array.isArray(held)) {
                return held.filter((child) => {
                    if (!child || typeof child !== 'object') {
                        return true;
                    }
                    const kind = (child as { kind?: unknown }).kind;
                    if (kind === 'localVariable') {
                        return false;
                    }
                    if (
                        kind === 'constant' &&
                        (child as { containerName?: unknown }).containerName !== undefined
                    ) {
                        return false;
                    }
                    return true;
                });
            }
            if (held instanceof Map) {
                return { '#map': [...held] };
            }
            if (held instanceof Set) {
                return { '#set': [...held] };
            }
            return held;
        }) ?? 'undefined'
    );
}

/**
 * The digest of one member of a collection: a record of the project index, usually, shared by
 * every module that sees it. Described whole once, then answered by identity.
 */
function memberDigest(value: unknown): string {
    if (value === null || typeof value !== 'object') {
        // The type rides along so that the string "1" and the number 1 stay apart.
        return `${typeof value}:${String(value)}`;
    }
    let digest = remembered.get(value);
    if (digest === undefined) {
        digest = hashText(describe(value));
        remembered.set(value, digest);
    }
    return digest;
}

/**
 * A running digest of a collection: its members folded in, in order, into the same two
 * independent 32-bit sums `hashText` keeps.
 *
 * FOLDED, NOT JOINED. A collection used to be the string of its members' digests joined and then
 * hashed, and most members are names - each module's options hold every name visible to it, so a
 * 240-module project built a `string:name` part for each of tens of thousands of names a module,
 * joined them and hashed the join: 280 ms of a pass on that project (measured 2026-12-06). Here a
 * name's characters go straight into the sums, a sixth to a third less. A member's kind and its
 * end go in too, so the string "1" and the number 1 stay apart and so do ["ab", "c"] and
 * ["a", "bc"]. Hashing each name once and remembering it was tried and saved nothing: looking a
 * name up costs what hashing it does.
 */
class Fold {
    private a: number;
    private b: number;
    private at = 0;

    constructor(kind: number) {
        this.a = Math.imul(0x811c9dc5 ^ kind, FNV_PRIME);
        this.b = 0x9747b28c ^ kind;
    }

    private add(code: number): void {
        this.a = Math.imul(this.a ^ code, FNV_PRIME);
        this.b = Math.imul(this.b ^ (code + this.at), 0x5bd1e995);
        this.b ^= this.b >>> 15;
        this.at += 1;
    }

    private text(kind: number, text: string): void {
        this.add(kind);
        for (let i = 0; i < text.length; i++) {
            this.add(text.charCodeAt(i));
        }
        // Past any character a name can hold, so a member's end cannot be read as more of it.
        this.add(0x10000);
    }

    member(value: unknown): void {
        if (typeof value === 'string') {
            this.text(1, value);
        } else if (value === null || typeof value !== 'object') {
            this.text(2, `${typeof value}:${String(value)}`);
        } else {
            this.text(3, fieldDigest(value));
        }
    }

    toString(): string {
        return (
            (this.a >>> 0).toString(16).padStart(8, '0') +
            (this.b >>> 0).toString(16).padStart(8, '0')
        );
    }
}

/**
 * The digest of one field of the options. A collection is its members in order, each record by
 * its own remembered digest, so two modules handed different arrays of the same records agree
 * without either array being described; anything else is described whole.
 */
function fieldDigest(value: unknown): string {
    if (value === null || typeof value !== 'object') {
        return memberDigest(value);
    }
    const known = remembered.get(value);
    if (known !== undefined) {
        return known;
    }

    let digest: string;
    if (Array.isArray(value) || value instanceof Set) {
        const fold = new Fold(Array.isArray(value) ? 0x61 : 0x73);
        for (const member of value) {
            fold.member(member);
        }
        digest = fold.toString();
    } else if (value instanceof Map) {
        const fold = new Fold(0x6d);
        for (const [key, member] of value) {
            fold.member(key);
            fold.member(member);
        }
        digest = fold.toString();
    } else {
        digest = hashText(describe(value));
    }
    remembered.set(value, digest);
    return digest;
}

/**
 * The digest of a module's cross-module options: equal for equal contents, and for all
 * practical purposes different when anything in them differs. Field order is the analyzer's
 * own, which is the same for every module of every project.
 */
export function factsDigest(options: object): string {
    const parts: string[] = [];
    for (const [name, value] of Object.entries(options)) {
        parts.push(`${name}:${fieldDigest(value)}`);
    }
    return hashText(parts.join('|'));
}
