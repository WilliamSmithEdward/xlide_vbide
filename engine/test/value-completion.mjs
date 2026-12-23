/*
 * Enum, Boolean, color, and label value completions across call arguments and assignments.
 *
 *   node test/value-completion.mjs
 */

import { startEngine } from './harness.mjs';

const { call, stop } = await startEngine('value-completion');
const CRLF = '\r\n';

let passed = 0;
const failures = [];
const check = (what, ok, detail) => {
    console.log(
        `  ${ok ? 'ok  ' : 'FAIL'} ${what}${detail !== undefined ? `  -- ${String(detail).slice(0, 140)}` : ''}`,
    );
    if (ok) {
        passed += 1;
    } else {
        failures.push(what);
    }
};

await call('initialize', {});

const BASE = [
    'Option Explicit',
    '',
    'Public Enum StatusKind',
    '    StatusOpen = 1',
    '    StatusClosed = 2',
    'End Enum',
    '',
    'Private Sub SetStatus(ByVal state As StatusKind)',
    'End Sub',
    '',
    'Public Sub Probe()',
    '    Dim myStyle As VbMsgBoxStyle',
    '    Dim flag As Boolean',
    '    __LINE__',
    'Done:',
    'End Sub',
].join(CRLF);

await call('project/open', {
    projectId: 'ValComp',
    generation: 1,
    modules: [{ moduleName: 'Main', type: 'standard', source: BASE.replace('__LINE__', '') }],
});

async function complete(line, triggerCharacter) {
    const source = BASE.replace('__LINE__', line);
    const offset = source.indexOf(line) + line.length;
    const result = await call('textDocument/completion', {
        projectId: 'ValComp',
        moduleName: 'Main',
        moduleType: 'standard',
        source,
        offset,
        ...(triggerCharacter !== undefined ? { triggerCharacter } : {}),
    });
    return result.items ?? [];
}

try {
    // 1. Built-in VBA enum argument (MsgBox Buttons)
    const msgComma = await complete('MsgBox "Hello world!",', ',');
    check(
        'MsgBox comma trigger offers VbMsgBoxStyle members',
        msgComma.some(
            (i) => i.label === 'vbYesNo' && i.kind === 'enumMember' && i.sortText === '0:vbYesNo',
        ) && msgComma.some((i) => i.label === 'vbOKOnly'),
        `${msgComma.length} item(s): ${msgComma
            .slice(0, 4)
            .map((i) => i.label)
            .join(', ')}`,
    );

    const msgSpace = await complete('MsgBox "Hello world!", ', ' ');
    check(
        'MsgBox comma+space trigger offers VbMsgBoxStyle members',
        msgSpace.some((i) => i.label === 'vbInformation') &&
            msgSpace.every((i) => i.kind === 'enumMember'),
        `${msgSpace.length} item(s)`,
    );

    // 2. Flag combinations (+ and Or)
    const msgPlus = await complete('MsgBox "Hello world!", vbYesNo +', '+');
    check(
        'MsgBox + trigger offers VbMsgBoxStyle members for combined flags',
        msgPlus.some((i) => i.label === 'vbQuestion'),
        `${msgPlus.length} item(s)`,
    );

    const msgPlusSpace = await complete('MsgBox "Hello world!", vbYesNo + ', ' ');
    check(
        "MsgBox '+ ' space trigger offers VbMsgBoxStyle members",
        msgPlusSpace.some((i) => i.label === 'vbCritical'),
        `${msgPlusSpace.length} item(s)`,
    );

    const msgOrSpace = await complete('MsgBox "Hello world!", vbYesNo Or ', ' ');
    check(
        "MsgBox 'Or ' space trigger offers VbMsgBoxStyle members",
        msgOrSpace.some((i) => i.label === 'vbDefaultButton2'),
        `${msgOrSpace.length} item(s)`,
    );

    // 3. Space after already-typed enum value stays quiet
    const afterValSpace = await complete('MsgBox "Hello world!", vbYesNo ', ' ');
    check(
        'space right after an enum value does not re-open the popup',
        afterValSpace.length === 0,
        `${afterValSpace.length} item(s)`,
    );

    // 4. Named enum argument (Buttons:=)
    const namedArg = await complete('MsgBox "Hello world!", Buttons:=', '=');
    check(
        'named enum argument := offers VbMsgBoxStyle members',
        namedArg.some((i) => i.label === 'vbOKCancel'),
        `${namedArg.length} item(s)`,
    );

    // 5. Non-enum parameter stays quiet on auto-triggers
    const nonEnumComma = await complete('MsgBox "Hello world!", vbOKOnly,', ',');
    const nonEnumSpace = await complete('MsgBox "Hello world!", vbOKOnly, ', ' ');
    check(
        'non-enum parameter (Title) stays quiet on comma and space',
        nonEnumComma.length === 0 && nonEnumSpace.length === 0,
        `comma=${nonEnumComma.length}, space=${nonEnumSpace.length}`,
    );

    // 6. User-defined Enum parameter (bare Sub call and parenthesized)
    const userEnumBare = await complete('SetStatus ', ' ');
    check(
        'bare Sub call space trigger offers user-defined Enum members',
        userEnumBare.some((i) => i.label === 'StatusOpen') &&
            userEnumBare.some((i) => i.label === 'StatusClosed'),
        userEnumBare.map((i) => i.label).join(', '),
    );

    const userEnumParen = await complete('Call SetStatus(', '(');
    check(
        'opening paren trigger offers user-defined Enum members',
        userEnumParen.some((i) => i.label === 'StatusOpen'),
        userEnumParen.map((i) => i.label).join(', '),
    );

    // 7. Host enum assignment (Application.Calculation = )
    const hostAssign = await complete('Application.Calculation = ', ' ');
    check(
        'host enum property assignment offers XlCalculation members',
        hostAssign.some((i) => i.label === 'xlCalculationAutomatic') &&
            hostAssign.some((i) => i.label === 'xlCalculationManual'),
        hostAssign.map((i) => i.label).join(', '),
    );

    // 8. Color assignment (Interior.Color =)
    const colorAssign = await complete('Range("A1").Interior.Color =', '=');
    check(
        'color property assignment offers RGB and ColorConstants',
        colorAssign.some((i) => i.label === 'RGB' && i.kind === 'color') &&
            colorAssign.some((i) => i.label === 'vbRed' && i.kind === 'color'),
        colorAssign
            .slice(0, 5)
            .map((i) => i.label)
            .join(', '),
    );

    // 9. Boolean assignment (flag =)
    const boolAssign = await complete('flag =', '=');
    check(
        'Boolean assignment offers True and False',
        boolAssign.some((i) => i.label === 'True') && boolAssign.some((i) => i.label === 'False'),
        boolAssign.map((i) => i.label).join(', '),
    );

    // 10. Non-enum assignment stays quiet on =
    const plainAssign = await complete('Dim n As Long: n =', '=');
    check(
        'plain Long assignment stays quiet on =',
        plainAssign.length === 0,
        `${plainAssign.length} item(s)`,
    );

    // 11. Procedure label completion after GoTo
    const gotoLabels = await complete('GoTo ', ' ');
    check(
        'GoTo space trigger offers enclosing procedure labels',
        gotoLabels.some((i) => i.label === 'Done'),
        gotoLabels.map((i) => i.label).join(', '),
    );

    // 12. Manual invoke (Ctrl+Space) prioritizes enum members above locals while keeping locals
    const manual = await complete('MsgBox "Hello world!", ');
    const enumItem = manual.find((i) => i.label === 'vbYesNo');
    const localItem = manual.find((i) => i.label === 'myStyle');
    check(
        'manual invoke includes enum members sorted first plus local variables',
        Boolean(enumItem && enumItem.sortText?.startsWith('0:') && localItem),
        `vbYesNo=${enumItem?.sortText}, myStyle=${localItem?.kind}`,
    );

    // 13. Comments and strings return empty
    const inComment = await complete(`' MsgBox "hi", `, ',');
    const inString = await complete('MsgBox "hi, ', ',');
    check(
        'comments and string literals return no completions',
        inComment.length === 0 && inString.length === 0,
        `comment=${inComment.length}, string=${inString.length}`,
    );

    // 14. Indexed receiver, With-block member, and line-numbered bare Sub calls on space
    const indexedSpace = await complete('Range("A1").PasteSpecial ', ' ');
    check(
        'indexed receiver space trigger offers XlPasteType members',
        indexedSpace.some((i) => i.label === 'xlPasteValues'),
        `${indexedSpace.length} item(s)`,
    );

    const withSource = 'With Range("A1")\r\n        .PasteSpecial ';
    const withSpace = await complete(withSource, ' ');
    check(
        'With-block member space trigger offers XlPasteType members',
        withSpace.some((i) => i.label === 'xlPasteValues'),
        `${withSpace.length} item(s)`,
    );

    const lineNumSpace = await complete('10 SetStatus ', ' ');
    check(
        'line-numbered bare Sub call space trigger offers user Enum members',
        lineNumSpace.some((i) => i.label === 'StatusOpen'),
        lineNumSpace.map((i) => i.label).join(', '),
    );

    // 15. Auto-triggered enum completion qualifies shadowed constants
    const shadowed = await complete('Dim vbOKOnly As Long\r\n    MsgBox "hi",', ',');
    const shadowedOk = shadowed.find((i) => i.label === 'vbOKOnly');
    check(
        'auto-triggered enum completion qualifies shadowed constant',
        Boolean(shadowedOk && shadowedOk.insertText === 'VBA.VbMsgBoxStyle.vbOKOnly'),
        JSON.stringify(shadowedOk),
    );

    // 16. Outline keeps procedures flat (no children) and avoids double ()() on array returns
    const outlineSrc = [
        'Option Explicit',
        'Public Function GetItems(ByVal count As Long) As String()',
        '    Dim localArr() As String',
        'End Function',
    ].join('\r\n');
    const outlineRes = await call('textDocument/outline', {
        projectId: 'proj',
        moduleName: 'Module1',
        moduleType: 'standard',
        source: outlineSrc,
    });
    const proc = outlineRes.procedures?.find((p) => p.name === 'GetItems');
    const sym = outlineRes.symbols?.find((s) => s.name === 'GetItems');
    check(
        'outline keeps procedures flat and formats array return without double ()()',
        Boolean(
            proc &&
            !proc.children &&
            proc.detail === 'As String()' &&
            sym &&
            sym.children?.length === 2,
        ),
        JSON.stringify({ proc, symChildren: sym?.children?.length }),
    );
} finally {
    await stop();
}

console.log(`\n${passed} passed, ${failures.length} failed`);
process.exit(failures.length === 0 ? 0 : 1);
