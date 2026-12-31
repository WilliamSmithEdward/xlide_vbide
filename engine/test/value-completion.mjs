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

    // 17. VBA special literals (Empty, Null, Nothing, True, False), Me, library qualifiers,
    //     VBA.Collection, Set/Is Space prioritization, As New, # directives, and $ functions (#629).
    const specialSrc = [
        'Option Explicit',
        '#Const MY_DEBUG = 1',
        'Public Sub SomeMethod(ByVal expression As Variant)',
        'End Sub',
        'Public Sub Caller()',
        '    Dim a As Variant',
        '    Dim obj As Object',
        '    Dim col As VBA.Collection',
        '    __LINE__',
        'End Sub',
    ].join(CRLF);

    const specialMarkerOffset = specialSrc.indexOf('__LINE__');

    async function completeSpecial(
        line,
        triggerCharacter,
        moduleType = 'standard',
        moduleName = 'Main',
    ) {
        const source = specialSrc.replace('__LINE__', line);
        const offset = specialMarkerOffset + line.length;
        const result = await call('textDocument/completion', {
            projectId: 'ValComp',
            moduleName,
            moduleType,
            source,
            offset,
            ...(triggerCharacter !== undefined ? { triggerCharacter } : {}),
        });
        return result.items ?? [];
    }

    async function hoverSpecial(line, needle, moduleType = 'standard', moduleName = 'Main') {
        const source = specialSrc.replace('__LINE__', line);
        const offset = specialMarkerOffset + line.indexOf(needle) + Math.floor(needle.length / 2);
        const res = await call('textDocument/hover', {
            projectId: 'ValComp',
            moduleName,
            moduleType,
            source,
            offset,
        });
        return res.hover ?? null;
    }

    const parenlessEmpty = await completeSpecial('SomeMethod Em');
    const emptyItem = parenlessEmpty.find((i) => i.label === 'Empty');
    check(
        'parenless Variant call argument offers Empty without call parentheses (#629)',
        Boolean(emptyItem && emptyItem.kind === 'value' && !emptyItem.insertText),
        JSON.stringify(emptyItem),
    );

    const cmpAll = await completeSpecial('If a = ');
    const cmpEmpty = await completeSpecial('If a = Em');
    check(
        'comparison expression offers Empty, Null, Nothing, True, and False (#629)',
        ['Empty', 'Null', 'Nothing', 'True', 'False'].every((lit) =>
            cmpAll.some((i) => i.label === lit && i.kind === 'value'),
        ) && cmpEmpty.some((i) => i.label === 'Empty' && i.kind === 'value'),
        cmpAll
            .filter((i) => i.kind === 'value')
            .map((i) => i.label)
            .join(', '),
    );

    const emptyHover = await hoverSpecial('If a = Empty Then', 'Empty');
    const nothingHover = await hoverSpecial('Set obj = Nothing', 'Nothing');
    const nullHover = await hoverSpecial('a = Null', 'Null');
    check(
        'hover describes Empty, Null, and Nothing special literals (#629)',
        Boolean(
            emptyHover?.signature?.includes('Empty') &&
            nullHover?.signature?.includes('Null') &&
            nothingHover?.signature?.includes('Nothing'),
        ),
        JSON.stringify({
            empty: emptyHover?.signature,
            null: nullHover?.signature,
            nothing: nothingHover?.signature,
        }),
    );

    const isSpace = await completeSpecial('If obj Is ', ' ');
    check(
        'Space after object comparison Is offers prioritized Nothing (#629)',
        isSpace.length === 1 &&
            isSpace[0].label === 'Nothing' &&
            isSpace[0].sortText === '0:Nothing',
        JSON.stringify(isSpace),
    );

    const setSpace = await completeSpecial('Set obj = ', ' ');
    check(
        'Space after Set assignment offers prioritized Nothing and New (#629)',
        setSpace.some((i) => i.label === 'Nothing' && i.sortText === '0:Nothing') &&
            setSpace.some((i) => i.label === 'New' && i.kind === 'keyword'),
        setSpace.map((i) => `${i.label}:${i.sortText ?? ''}`).join(', '),
    );

    const asNew = await completeSpecial('Dim x As N');
    check(
        'Dim x As N prepends As New keyword completion (#629)',
        asNew.length > 0 && asNew[0].label === 'New' && asNew[0].kind === 'keyword',
        JSON.stringify(asNew[0]),
    );

    const typeOfIs = await completeSpecial('If TypeOf obj Is ', ' ');
    check(
        'Space after TypeOf <expr> Is offers host/project types (#629)',
        typeOfIs.some((i) => i.label === 'Worksheet'),
        typeOfIs
            .slice(0, 8)
            .map((i) => i.label)
            .join(', '),
    );

    const vbaDot = await completeSpecial('VBA.', '.');
    const vbaLeft = vbaDot.find((i) => i.label === 'Left');
    const vbaCrLf = vbaDot.find((i) => i.label === 'vbCrLf');
    const stringsMod = vbaDot.find((i) => i.label === 'Strings');
    const vbaLeftDollar = await completeSpecial('a = VBA.Left$');
    const leftDollar = vbaLeftDollar.find((i) => i.label === 'Left$');
    check(
        'VBA. offers Left, vbCrLf (constant), Strings (module), and VBA.Left$ without brackets (#629)',
        Boolean(
            vbaLeft &&
            vbaCrLf?.kind === 'constant' &&
            stringsMod?.kind === 'module' &&
            leftDollar &&
            leftDollar.insertText === undefined,
        ),
        JSON.stringify({ vbaLeft: vbaLeft?.label, vbaCrLf, stringsMod, leftDollar }),
    );

    const colMembers = await completeSpecial('col.', '.');
    check(
        'VBA.Collection variable offers Add, Count, Item, and Remove (#629)',
        ['Add', 'Count', 'Item', 'Remove'].every((m) => colMembers.some((i) => i.label === m)),
        colMembers.map((i) => i.label).join(', '),
    );

    const leftSigSrc = specialSrc.replace('__LINE__', 'a = VBA.Left$(');
    const leftSigRes = await call('textDocument/signatureHelp', {
        projectId: 'ValComp',
        moduleName: 'Main',
        moduleType: 'standard',
        source: leftSigSrc,
        offset: leftSigSrc.indexOf('VBA.Left$(') + 'VBA.Left$('.length,
    });
    const leftSig = leftSigRes.signature ?? null;
    const leftHover = await hoverSpecial('a = VBA.Left$("abc", 1)', 'Left$');
    check(
        'VBA.Left$ resolves signature help and hover with glued $ suffix (#629)',
        Boolean(leftSig?.label?.includes('Left$') && leftHover?.signature?.includes('Left$')),
        JSON.stringify({ sig: leftSig?.label, hover: leftHover?.signature }),
    );

    const lineStartHash = await completeSpecial('#', '#');
    const partialHashConst = await completeSpecial('#Con');
    const partialHashElse = await completeSpecial('#El');
    const partialHashEndIf = await completeSpecial('#EndIf');
    const dateLiteralHash = await completeSpecial('a = #', '#');
    const condVba = await completeSpecial('#If VB');
    const condCustom = await completeSpecial('#If MY');
    const vba7Hover = await hoverSpecial('#If VBA7 Then', 'VBA7');
    check(
        'line-start # and partial #Con/#El/#EndIf complete directives, date-literal # stays quiet, and #If completes/hovers VBA7 + #Const (#629)',
        lineStartHash.some((i) => i.label === '#Const') &&
            lineStartHash.some((i) => i.label.startsWith('#If')) &&
            partialHashConst.some((i) => i.label === '#Const') &&
            partialHashElse.some((i) => i.label === '#ElseIf') &&
            partialHashElse.some((i) => i.label === '#Else') &&
            partialHashEndIf.some((i) => i.label === '#End If') &&
            dateLiteralHash.length === 0 &&
            condVba.some((i) => i.label === 'VBA7') &&
            condCustom.some((i) => i.label === 'MY_DEBUG') &&
            Boolean(vba7Hover?.signature?.includes('VBA7')),
        JSON.stringify({
            hashLabels: lineStartHash.map((i) => i.label),
            partialHashConst: partialHashConst.map((i) => i.label),
            partialHashElse: partialHashElse.map((i) => i.label),
            partialHashEndIf: partialHashEndIf.map((i) => i.label),
            dateHashCount: dateLiteralHash.length,
            condVba: condVba.map((i) => i.label),
            condCustom: condCustom.map((i) => i.label),
            vba7Hover: vba7Hover?.signature,
        }),
    );

    await call('project/open', {
        projectId: 'ValCompObj',
        generation: 1,
        modules: [
            { moduleName: 'Main', type: 'standard', source: specialSrc.replace('__LINE__', '') },
            {
                moduleName: 'Sheet1',
                type: 'document',
                documentClass: 'Worksheet',
                source: specialSrc.replace('__LINE__', ''),
            },
            {
                moduleName: 'IWorker',
                type: 'class',
                source: 'Option Explicit\r\nPublic Sub Work()\r\nEnd Sub',
            },
        ],
    });
    const meInStd = await completeSpecial('a = M', undefined, 'standard', 'Main');
    const sheetSrc = specialSrc.replace('__LINE__', 'Set obj = M');
    const meInSheet =
        (
            await call('textDocument/completion', {
                projectId: 'ValCompObj',
                moduleName: 'Sheet1',
                moduleType: 'document',
                source: sheetSrc,
                offset: sheetSrc.indexOf('Set obj = M') + 'Set obj = M'.length,
            })
        ).items ?? [];
    const meItem = meInSheet.find((i) => i.label === 'Me');
    const implSrc = 'Option Explicit\r\nImplements ';
    const implItems =
        (
            await call('textDocument/completion', {
                projectId: 'ValCompObj',
                moduleName: 'Main',
                moduleType: 'class',
                source: implSrc,
                offset: implSrc.length,
                triggerCharacter: ' ',
            })
        ).items ?? [];
    check(
        'Me is offered with host-aware detail in object modules, omitted in standard modules, and Implements offers classes (#629)',
        !meInStd.some((i) => i.label === 'Me') &&
            Boolean(meItem && /Worksheet/i.test(meItem.detail ?? '')) &&
            implItems.some((i) => i.label === 'IWorker'),
        JSON.stringify({
            stdHasMe: meInStd.some((i) => i.label === 'Me'),
            meItem,
            impl: implItems.slice(0, 6).map((i) => i.label),
        }),
    );

    // Line-continuation `_` must never trigger completions (#650), even when the project holds
    // localized workbook/worksheet codenames or identifiers containing `_` (such as Polish Excel's
    // `Ten_skoroszyt` or user variable `my_var`).
    const contProjectId = 'ValCompCont650';
    const contBase = [
        'Option Explicit',
        '',
        'Private my_var As String',
        '',
        'Public Sub Demo()',
        '    Dim żółć_val As String',
        '    __LINE__',
        'Done:',
        'End Sub',
    ].join(CRLF);
    await call('project/open', {
        projectId: contProjectId,
        generation: 1,
        modules: [
            {
                moduleName: 'Ten_skoroszyt',
                type: 'document',
                documentClass: 'Workbook',
                source: 'Option Explicit',
            },
            {
                moduleName: 'ModCont',
                type: 'standard',
                source: contBase.replace('__LINE__', ''),
            },
        ],
    });
    const completeCont = async (source, offset, triggerCharacter) =>
        (
            await call('textDocument/completion', {
                projectId: contProjectId,
                moduleName: 'ModCont',
                moduleType: 'standard',
                source,
                offset,
                ...(triggerCharacter !== undefined ? { triggerCharacter } : {}),
            })
        ).items ?? [];

    const contLineCases = [
        ['Const & _', 'Const str As String = "text 1 " & _'],
        ['Const & _ with trailing space', 'Const str As String = "text 1 " & _ '],
        ['Const &_', 'Const str As String = "text 1 " &_'],
        ['plus _', 'my_var = "a" + _'],
        ['MsgBox comma _', 'MsgBox "a", _'],
        ['assignment _', 'my_var = _'],
        ['open paren _', 'Call SetStatus( _'],
        ['Dim As _', 'Dim x As _'],
        ['GoTo _', 'GoTo _'],
        ['dot space _', 'ActiveSheet. _'],
        ['dot bare _', 'ActiveSheet._'],
        ['bare indented _', '_'],
    ];
    for (const [label, line] of contLineCases) {
        const src = contBase.replace('__LINE__', line);
        const offset = src.indexOf(line) + line.length;
        const items = await completeCont(src, offset);
        check(
            `line continuation suppresses completions for ${label} (#650)`,
            items.length === 0,
            `${items.length} item(s): ${items
                .slice(0, 5)
                .map((i) => i.label)
                .join(', ')}`,
        );
    }

    // Cursor placed right after `_` on a line that ALREADY continues onto a second physical line.
    const existingContLine = 'Const str As String = "text 1 " & _';
    const existingContSrc = contBase.replace(
        '__LINE__',
        `${existingContLine}${CRLF}        "text 2"`,
    );
    const existingContItems = await completeCont(
        existingContSrc,
        existingContSrc.indexOf(existingContLine) + existingContLine.length,
    );
    check(
        'cursor after `_` on an already-continued line returns 0 completions (#650)',
        existingContItems.length === 0,
        `${existingContItems.length} item(s)`,
    );

    // On the NEXT physical line after `&\r\n`, completions resume normally (including Ten_skoroszyt
    // and my_var).
    const nextLineMarker = `${existingContLine}${CRLF}        Ten_`;
    const nextLineSrc = contBase.replace('__LINE__', nextLineMarker);
    const nextLineItems = await completeCont(
        nextLineSrc,
        nextLineSrc.indexOf(nextLineMarker) + nextLineMarker.length,
    );
    check(
        'next line after `& _` still offers Ten_skoroszyt when typing `Ten_` (#650)',
        nextLineItems.some((i) => i.label === 'Ten_skoroszyt'),
        nextLineItems
            .slice(0, 6)
            .map((i) => i.label)
            .join(', '),
    );

    // Identifiers containing `_` (ASCII and Polish Unicode) still complete normally.
    const myPrefixLine = 'my_var = my_';
    const myPrefixSrc = contBase.replace('__LINE__', myPrefixLine);
    const myPrefixItems = await completeCont(
        myPrefixSrc,
        myPrefixSrc.indexOf(myPrefixLine) + myPrefixLine.length,
    );
    const plPrefixLine = 'my_var = żółć_';
    const plPrefixSrc = contBase.replace('__LINE__', plPrefixLine);
    const plPrefixItems = await completeCont(
        plPrefixSrc,
        plPrefixSrc.indexOf(plPrefixLine) + plPrefixLine.length,
    );
    check(
        'identifiers containing `_` (`my_`, `żółć_`) still complete normally (#650)',
        myPrefixItems.some((i) => i.label === 'my_var') &&
            plPrefixItems.some((i) => i.label === 'żółć_val'),
        JSON.stringify({
            my: myPrefixItems.map((i) => i.label),
            pl: plPrefixItems.map((i) => i.label),
        }),
    );

    // Localized enum-shadowing check: Japanese locale keeps unshadowed enum values bare (no bogus
    // qualification) and does not duplicate preferred enum entries.
    await call('workspace/setLocale', { locale: 'ja' });
    try {
        const jaSrc = 'Option Explicit\r\nSub S()\r\n    MsgBox "hi", \r\nEnd Sub';
        const jaItems =
            (
                await call('textDocument/completion', {
                    projectId: 'ValComp',
                    moduleName: 'Main',
                    moduleType: 'standard',
                    source: jaSrc,
                    offset: jaSrc.indexOf('"hi", ') + '"hi", '.length,
                })
            ).items ?? [];
        const vbYesItems = jaItems.filter((i) => i.label === 'vbYesNo');
        check(
            'localized Japanese locale avoids duplicate or falsely qualified enum values (#629)',
            vbYesItems.length === 1 && !vbYesItems[0].insertText,
            JSON.stringify(vbYesItems),
        );
    } finally {
        await call('workspace/setLocale', { locale: 'en' });
    }

    // 18. Context-sensitive Exit statement & follower completions across standalone, single-line
    //     If/ElseIf/Else, colon-separated, loop-nested, and line-numbered contexts (#651).
    async function completeRaw(source, needle, triggerCharacter) {
        const offset = source.indexOf(needle) + needle.length;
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

    const subIfEx = await completeRaw(
        'Public Sub TestSub()\r\n    If True Then ex\r\nEnd Sub',
        'If True Then ex',
    );
    const subIfExitWord = await completeRaw(
        'Public Sub TestSub()\r\n    If True Then exit\r\nEnd Sub',
        'If True Then exit',
    );
    const subIfExitSpace = await completeRaw(
        'Public Sub TestSub()\r\n    If True Then Exit \r\nEnd Sub',
        'If True Then Exit ',
        ' ',
    );
    const subIfExitSu = await completeRaw(
        'Public Sub TestSub()\r\n    If True Then Exit su\r\nEnd Sub',
        'If True Then Exit su',
    );
    const subIfExitFu = await completeRaw(
        'Public Sub TestSub()\r\n    If True Then Exit fu\r\nEnd Sub',
        'If True Then Exit fu',
    );
    check(
        'single-line If True Then inside Sub hints only Exit Sub and Sub without illegal targets (#651)',
        subIfEx.some((i) => i.label === 'Exit Sub') &&
            !subIfEx.some((i) =>
                ['Exit Function', 'Exit Property', 'Exit For', 'Exit Do'].includes(i.label),
            ) &&
            subIfExitWord.length === 1 &&
            subIfExitWord[0].label === 'Exit Sub' &&
            subIfExitSpace.length === 1 &&
            subIfExitSpace[0].label === 'Sub' &&
            subIfExitSpace[0].insertText === 'Sub' &&
            subIfExitSu.length === 1 &&
            subIfExitSu[0].label === 'Sub' &&
            subIfExitFu.length === 0,
        JSON.stringify({
            ex: subIfEx.filter((i) => i.label.startsWith('Exit')).map((i) => i.label),
            exit: subIfExitWord.map((i) => i.label),
            space: subIfExitSpace.map((i) => i.label),
            su: subIfExitSu.map((i) => i.label),
            fuCount: subIfExitFu.length,
        }),
    );

    const fnStandaloneEx = await completeRaw(
        'Public Function TestFn() As Long\r\n    ex\r\nEnd Function',
        '    ex',
    );
    const fnStandaloneExitSpace = await completeRaw(
        'Public Function TestFn() As Long\r\n    Exit \r\nEnd Function',
        '    Exit ',
        ' ',
    );
    const fnIfExitSpace = await completeRaw(
        'Public Function TestFn() As Long\r\n    If True Then Exit \r\nEnd Function',
        'If True Then Exit ',
        ' ',
    );
    const fnIfExitFu = await completeRaw(
        'Public Function TestFn() As Long\r\n    If True Then Exit fu\r\nEnd Function',
        'If True Then Exit fu',
    );
    const propExitSpace = await completeRaw(
        'Public Property Get Value() As Long\r\n    Exit \r\nEnd Property',
        '    Exit ',
        ' ',
    );
    check(
        'Function and Property procedures offer only Exit Function / Function and Exit Property / Property (#651)',
        fnStandaloneEx.some(
            (i) => i.label === 'Exit Function' && i.sortText === '000:Exit Function',
        ) &&
            !fnStandaloneEx.some((i) => i.label === 'Exit Sub') &&
            fnStandaloneExitSpace.length === 1 &&
            fnStandaloneExitSpace[0].label === 'Function' &&
            fnIfExitSpace.length === 1 &&
            fnIfExitSpace[0].label === 'Function' &&
            fnIfExitFu.length === 1 &&
            fnIfExitFu[0].label === 'Function' &&
            propExitSpace.length === 1 &&
            propExitSpace[0].label === 'Property',
        JSON.stringify({
            fnEx: fnStandaloneEx.filter((i) => i.label.startsWith('Exit')).map((i) => i.label),
            fnSpace: fnStandaloneExitSpace.map((i) => i.label),
            fnIfSpace: fnIfExitSpace.map((i) => i.label),
            propSpace: propExitSpace.map((i) => i.label),
        }),
    );

    const nestedLoopSrc = [
        'Public Function Scan() As Long',
        '    Dim i As Long',
        '    For i = 1 To 5',
        '        Do',
        '            Exit ',
        '        Loop',
        '    Next i',
        'End Function',
    ].join(CRLF);
    const nestedLoopExit = await completeRaw(nestedLoopSrc, '            Exit ', ' ');

    const afterClosedLoopSrc = [
        'Public Sub AfterLoop()',
        '    Dim i As Long, j As Long',
        '    For i = 1 To 2',
        '        For j = 1 To 2',
        '        Next j, i',
        '    Exit ',
        'End Sub',
    ].join(CRLF);
    const afterClosedLoopExit = await completeRaw(afterClosedLoopSrc, '    Exit ', ' ');

    const colonLoopSrc =
        'Public Sub InlineLoop()\r\n    Dim n As Long\r\n    Do: n = n + 1: If n > 3 Then Exit \r\nEnd Sub';
    const colonLoopExit = await completeRaw(colonLoopSrc, 'If n > 3 Then Exit ', ' ');
    check(
        'nested For/Do loops order Exit targets innermost-first and drop loops once closed (#651)',
        JSON.stringify(nestedLoopExit.map((i) => i.label)) ===
            JSON.stringify(['Do', 'For', 'Function']) &&
            JSON.stringify(afterClosedLoopExit.map((i) => i.label)) === JSON.stringify(['Sub']) &&
            JSON.stringify(colonLoopExit.map((i) => i.label)) === JSON.stringify(['Do', 'Sub']),
        JSON.stringify({
            nested: nestedLoopExit.map((i) => i.label),
            afterClosed: afterClosedLoopExit.map((i) => i.label),
            colonLoop: colonLoopExit.map((i) => i.label),
        }),
    );

    const elseIfEx = await completeRaw(
        'Public Sub TestSub()\r\n    If False Then\r\n    ElseIf True Then ex\r\n    End If\r\nEnd Sub',
        'ElseIf True Then ex',
    );
    const elseIfExitSpace = await completeRaw(
        'Public Sub TestSub()\r\n    If False Then\r\n    ElseIf True Then Exit \r\n    End If\r\nEnd Sub',
        'ElseIf True Then Exit ',
        ' ',
    );
    const elseBranchExitSpace = await completeRaw(
        'Public Sub TestSub()\r\n    Dim x As Long\r\n    If False Then x = 1 Else Exit \r\nEnd Sub',
        'Else Exit ',
        ' ',
    );
    const lineNumExitSpace = await completeRaw(
        'Public Sub TestSub()\r\n    10 Exit \r\nEnd Sub',
        '10 Exit ',
        ' ',
    );
    const lineNumIfExitSpace = await completeRaw(
        'Public Sub TestSub()\r\n    20 If True Then Exit \r\nEnd Sub',
        '20 If True Then Exit ',
        ' ',
    );
    const topLevelFallback = await completeRaw('Exit ', 'Exit ', ' ');
    check(
        'ElseIf Then, Else, and line-numbered statements complete Exit targets while top-level keeps all 5 forms (#651)',
        elseIfEx.some((i) => i.label === 'Exit Sub') &&
            elseIfExitSpace.length === 1 &&
            elseIfExitSpace[0].label === 'Sub' &&
            elseBranchExitSpace.length === 1 &&
            elseBranchExitSpace[0].label === 'Sub' &&
            lineNumExitSpace.length === 1 &&
            lineNumExitSpace[0].label === 'Sub' &&
            lineNumIfExitSpace.length === 1 &&
            lineNumIfExitSpace[0].label === 'Sub' &&
            topLevelFallback.length === 5,
        JSON.stringify({
            elseIfEx: elseIfEx.filter((i) => i.label.startsWith('Exit')).map((i) => i.label),
            elseIfSpace: elseIfExitSpace.map((i) => i.label),
            elseSpace: elseBranchExitSpace.map((i) => i.label),
            lineNumSpace: lineNumExitSpace.map((i) => i.label),
            lineNumIfSpace: lineNumIfExitSpace.map((i) => i.label),
            topLevel: topLevelFallback.map((i) => i.label),
        }),
    );

    // Hardened edge cases: #If/#Else alternative loop openers, Then: colon idiom, Unicode
    // identifiers starting with For/Do/Next/Loop, line continuations, and Property Let/Set (#651).
    const condLoopSrc = [
        'Public Sub CondLoop()',
        '    Dim i As Long',
        '#If VBA7 Then',
        '    For i = 1 To 10',
        '#Else',
        '    For i = 1 To 5',
        '#End If',
        '        If i = 3 Then Exit ',
        '    Next i',
        '    Exit ',
        'End Sub',
    ].join(CRLF);
    const condInsideOffset =
        condLoopSrc.indexOf('If i = 3 Then Exit ') + 'If i = 3 Then Exit '.length;
    const condAfterOffset = condLoopSrc.lastIndexOf('    Exit ') + '    Exit '.length;
    const condInside =
        (
            await call('textDocument/completion', {
                projectId: 'ValComp',
                moduleName: 'Main',
                moduleType: 'standard',
                source: condLoopSrc,
                offset: condInsideOffset,
                triggerCharacter: ' ',
            })
        ).items ?? [];
    const condAfter =
        (
            await call('textDocument/completion', {
                projectId: 'ValComp',
                moduleName: 'Main',
                moduleType: 'standard',
                source: condLoopSrc,
                offset: condAfterOffset,
                triggerCharacter: ' ',
            })
        ).items ?? [];

    const thenColonLoopSrc = [
        'Public Sub ThenColon()',
        '    If True Then: Do',
        '        Exit ',
        '    Loop',
        'End Sub',
    ].join(CRLF);
    const thenColonLoopExit = await completeRaw(thenColonLoopSrc, '        Exit ', ' ');

    const unicodeVarSrc = [
        'Public Sub UnicodeNames()',
        '    Dim Forä As Long, Doя As Long, Nextü As Long',
        '    Forä = 1',
        '    Doя = 2',
        '    Nextü = 3',
        '    Exit ',
        'End Sub',
    ].join(CRLF);
    const unicodeVarExit = await completeRaw(unicodeVarSrc, '    Exit ', ' ');

    const continuationSrc = [
        'Public Static Function ContFn() As Long',
        '    If True _',
        '        Then Exit ',
        'End Function',
    ].join(CRLF);
    const continuationExit = await completeRaw(continuationSrc, '        Then Exit ', ' ');

    const propSetSrc = [
        'Friend Property Set Target(ByVal obj As Object)',
        '    If obj Is Nothing Then: Exit ',
        'End Property',
    ].join(CRLF);
    const propSetExit = await completeRaw(propSetSrc, 'Then: Exit ', ' ');

    check(
        '#If/#Else loop arms close cleanly without phantom targets, Then: Do/Exit, Unicode names, _ continuations, and Static/Friend headers resolve exact Exit targets (#651)',
        JSON.stringify(condInside.map((i) => i.label)) === JSON.stringify(['For', 'Sub']) &&
            JSON.stringify(condAfter.map((i) => i.label)) === JSON.stringify(['Sub']) &&
            JSON.stringify(thenColonLoopExit.map((i) => i.label)) ===
                JSON.stringify(['Do', 'Sub']) &&
            JSON.stringify(unicodeVarExit.map((i) => i.label)) === JSON.stringify(['Sub']) &&
            JSON.stringify(continuationExit.map((i) => i.label)) === JSON.stringify(['Function']) &&
            JSON.stringify(propSetExit.map((i) => i.label)) === JSON.stringify(['Property']),
        JSON.stringify({
            condInside: condInside.map((i) => i.label),
            condAfter: condAfter.map((i) => i.label),
            thenColonLoop: thenColonLoopExit.map((i) => i.label),
            unicodeVar: unicodeVarExit.map((i) => i.label),
            continuation: continuationExit.map((i) => i.label),
            propSet: propSetExit.map((i) => i.label),
        }),
    );

    // 19. Post-v1.11.1 audit regressions: `Dim b As ` Space trigger includes `New`, block-If `Else Exit `,
    //     and `#If` / `#Else` sibling `Next` closers do not double-pop an outer loop (#629, #651).
    const asSpaceItems = await completeSpecial('Dim b As ', ' ');
    check(
        '`Dim b As ` space trigger includes prioritized `New` keyword alongside types (#629)',
        Boolean(
            asSpaceItems.find(
                (i) => i.label === 'New' && i.kind === 'keyword' && i.sortText === '0:New',
            ),
        ),
        asSpaceItems
            .slice(0, 8)
            .map((i) => i.label)
            .join(', '),
    );

    const blockElseExitSrc = [
        'Public Sub BlockElseSub()',
        '    For i = 1 To 3',
        '        If i = 2 Then',
        '            Debug.Print i',
        '        Else Exit ',
        '        End If',
        '    Next i',
        'End Sub',
    ].join(CRLF);
    const blockElseExit = await completeRaw(blockElseExitSrc, '        Else Exit ', ' ');

    const lineNumElseExitSrc = [
        'Public Function NumberedElseFn() As Long',
        '    If True Then',
        '        NumberedElseFn = 1',
        '    20 Else Exit ',
        '    End If',
        'End Function',
    ].join(CRLF);
    const lineNumElseExit = await completeRaw(lineNumElseExitSrc, '    20 Else Exit ', ' ');

    const condSiblingClosersSrc = [
        'Public Sub SiblingClosers()',
        '    Dim outerIdx As Long, innerIdx As Long',
        '    For outerIdx = 1 To 3',
        '        For innerIdx = 1 To 3',
        '#If Win64 Then',
        '        Next innerIdx',
        '#Else',
        '        Next innerIdx',
        '#End If',
        '        Exit ',
        '    Next outerIdx',
        'End Sub',
    ].join(CRLF);
    const condSiblingClosersExit = await completeRaw(condSiblingClosersSrc, '        Exit ', ' ');

    check(
        'block `Else Exit ` / `20 Else Exit ` offer exact Exit targets and `#If`/`#Else` sibling `Next` preserves outer loop (#651)',
        JSON.stringify(blockElseExit.map((i) => i.label)) === JSON.stringify(['For', 'Sub']) &&
            JSON.stringify(lineNumElseExit.map((i) => i.label)) === JSON.stringify(['Function']) &&
            JSON.stringify(condSiblingClosersExit.map((i) => i.label)) ===
                JSON.stringify(['For', 'Sub']),
        JSON.stringify({
            blockElseExit: blockElseExit.map((i) => i.label),
            lineNumElseExit: lineNumElseExit.map((i) => i.label),
            condSiblingClosersExit: condSiblingClosersExit.map((i) => i.label),
        }),
    );
} finally {
    await stop();
}

console.log(`\n${passed} passed, ${failures.length} failed`);
process.exit(failures.length === 0 ? 0 : 1);
