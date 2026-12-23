// Serves semantic tokens by reusing the editor extension's type-reference collectors.
//
// The surface's own tokenizer already colours the project's words: `project/open` hands it every
// name that denotes a type and every name that denotes a procedure, and its grammar paints them.
// That gets `ROneCOne.Create(...)` reading as a type and a call. What a grammar cannot do is tell
// a class from an enum from a user-defined type, or tell a host global from a local that shadows
// its name - those need the analysis, and this is where it comes from.
//
// Four collectors, the same set the extension uses: type references resolved against the project's
// own types, host globals that no declaration in the module has shadowed, resolved method calls
// on a form's designer-declared controls (xlide_vscode#20), and resolved method calls on a host
// receiver (xlide_vscode#29) - `RegionPick.AddItem` and `ActiveSheet.Calculate` paint the way
// `Len` does, while a property read or an unresolved member stays untouched.

import {
    collectHostGlobalTokens,
    collectHostMemberMethodTokens,
    collectImplicitMemberMethodTokens,
    resolveTypeSemanticTokens,
} from '../../../xlide_vscode/src/analyzer';
import { assembleContext } from './moduleContext';
import type { ModulePayload, SemanticTokenPayload, SemanticTokensParams } from './protocol';

export function semanticTokensFor(
    seeded: readonly ModulePayload[],
    params: SemanticTokensParams & { source: string },
): SemanticTokenPayload[] {
    const ctx = assembleContext(seeded, params);

    const tokens = [
        ...resolveTypeSemanticTokens(params.source, {
            projectTypes: ctx.projectTypes,
            model: ctx.hostModel,
        }),
        // The host's own globals when the host is not Excel: in Word, ActiveDocument colours
        // and ActiveSheet does not. The controls ride along as shadows (xlide_vscode#30): a
        // form control named exactly like a host global wins the binding inside its form, so
        // the receiver must not wear the global's tint there. Since xlide_vscode#35 this same
        // walk also paints resolved host CONSTANTS as enumMember - xlLandscape joins xlUp in
        // one tier - which the page's legend and theme carry.
        ...collectHostGlobalTokens(params.source, ctx.hostModel, ctx.implicitMembers),
        // The collector guards meType itself - only an MSForms.* type engages it - so a
        // worksheet's Excel.Worksheet passes through as an early return, not a special case here.
        ...collectImplicitMemberMethodTokens(params.source, {
            implicitMembers: ctx.implicitMembers,
            meType: ctx.meType,
        }),
        // Host receivers join #20's convention (xlide_vscode#29): ActiveSheet.Calculate and
        // Word's ActiveDocument.FitToPages paint the way RegionPick.AddItem does. Controls ride
        // along as implicitMembers because inside a form their names bind before the host's,
        // and meType lets Me paint in a document module (#31) - Me.Calculate beside
        // Sheet1.Calculate reads as one thing. An MSForms meType stays the implicit
        // collector's business; the collector leaves it alone by its own rule.
        ...collectHostMemberMethodTokens(params.source, {
            model: ctx.hostModel,
            codeNames: ctx.codeNames,
            implicitMembers: ctx.implicitMembers,
            meType: ctx.meType,
            meProjectType: ctx.designerClass ? ctx.meProjectType : undefined,
            // Declared locals paint their host members since xlide_vscode#33, and resolving
            // `Dim rng As Range` must let a PROJECT class named Range win over the host's.
            projectTypes: ctx.projectTypes,
        }),
    ];

    // Sorted by position, because the surface encodes them as deltas from the token before and
    // an out-of-order pair would place every token after it wrongly. The two collectors each
    // scan the module independently, so their outputs interleave rather than concatenate.
    return tokens
        .map((token) => ({
            start: token.span.start,
            end: token.span.end,
            type: token.tokenType,
            ...(token.modifiers?.length ? { modifiers: [...token.modifiers] } : {}),
        }))
        .sort((left, right) => left.start - right.start || left.end - right.end);
}
