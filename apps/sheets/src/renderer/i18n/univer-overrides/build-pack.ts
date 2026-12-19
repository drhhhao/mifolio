/**
 * Expands a flat, strongly-typed dictionary of visible Univer UI labels into
 * the nested namespace structure expected by Univer's LocaleService. Used by
 * the 8 languages that @univerjs/preset-sheets-* does not ship packs for
 * (cs, he, hi, hu, ms, nl, th, tr), laid on top of the en-US base packs.
 */
export interface UniverUiStrings {
  // Common buttons & dialogs
  readonly ok: string
  readonly cancel: string
  readonly close: string
  readonly confirm: string
  readonly none: string
  readonly moreColors: string
  readonly previous: string
  readonly next: string
  readonly done: string
  readonly remove: string
  readonly removeAll: string
  readonly add: string
  readonly edit: string
  readonly search: string
  readonly selectAll: string
  readonly empty: string
  readonly loading: string
  readonly error: string
  readonly warning: string

  // Sheet bar & tabs
  readonly sheet: string
  readonly sheetCopy: string
  readonly rename: string
  readonly delete: string
  readonly copy: string
  readonly hide: string
  readonly unhide: string
  readonly moveLeft: string
  readonly moveRight: string
  readonly changeColor: string
  readonly resetColor: string
  readonly deleteSheet: string
  readonly deleteSheetConfirm: string
  readonly protectSheet: string
  readonly unprotectSheet: string
  readonly untitled: string

  // Grid context menu
  readonly cut: string
  readonly paste: string
  readonly pasteSpecial: string
  readonly pasteValue: string
  readonly pasteFormat: string
  readonly pasteColWidth: string
  readonly pasteBesidesBorder: string
  readonly insert: string
  readonly insertRow: string
  readonly insertRowAbove: string
  readonly insertRowsAboveSuffix: string
  readonly insertRowsBelowSuffix: string
  readonly insertCol: string
  readonly insertColLeft: string
  readonly insertColsLeftSuffix: string
  readonly insertColsRightSuffix: string
  readonly insertCell: string
  readonly deleteCell: string
  readonly deleteSelectedRow: string
  readonly deleteSelectedCol: string
  readonly hideSelectedRow: string
  readonly unhideRow: string
  readonly rowHeight: string
  readonly hideSelectedCol: string
  readonly unhideCol: string
  readonly colWidth: string
  readonly fitContent: string
  readonly clear: string
  readonly clearContents: string
  readonly clearFormats: string
  readonly clearAll: string
  readonly freeze: string
  readonly freezeFirstRow: string
  readonly freezeFirstCol: string
  readonly cancelFreeze: string
  readonly protectRange: string
  readonly editProtectRange: string
  readonly textToNumber: string

  // AutoFill menu
  readonly autoFillCopy: string
  readonly autoFillSeries: string
  readonly autoFillFormatOnly: string
  readonly autoFillNoFormat: string

  // Status bar stats
  readonly sum: string
  readonly average: string
  readonly min: string
  readonly max: string
  readonly numCount: string
  readonly count: string
  readonly clickToCopy: string
  readonly copied: string

  // Number stored as text alert
  readonly numberStoredAsText: string

  // Filter panel
  readonly toggleFilter: string
  readonly clearFilter: string
  readonly byValues: string
  readonly byColors: string
  readonly byConditions: string
  readonly filterByFillColor: string
  readonly filterByTextColor: string
  readonly searchPlaceholder: string
  readonly inputValues: string
  readonly and: string
  readonly or: string
  readonly isEmpty: string
  readonly isNotEmpty: string
  readonly textContains: string
  readonly textNotContains: string
  readonly startsWith: string
  readonly endsWith: string
  readonly equals: string
  readonly notEqual: string
  readonly greaterThan: string
  readonly greaterThanOrEqual: string
  readonly lessThan: string
  readonly lessThanOrEqual: string
  readonly between: string
  readonly notBetween: string
  readonly custom: string

  // Sort UI
  readonly sort: string
  readonly sortAsc: string
  readonly sortDesc: string
  readonly customSort: string
  readonly firstRowHeader: string
  readonly addCondition: string

  // Conditional formatting
  readonly cfTitle: string
  readonly cfManage: string
  readonly cfCreate: string
  readonly cfClearRange: string
  readonly cfClearSheet: string
  readonly cfCreateRule: string
  readonly cfApplyRange: string
  readonly cfHighlightCell: string
  readonly cfDataBar: string
  readonly cfColorScale: string
  readonly cfIconSet: string
  readonly cfFormula: string
  readonly cfDuplicates: string
  readonly cfUnique: string
  readonly cfTop: string
  readonly cfBottom: string
  readonly cfEntireSheet: string
  readonly cfSelectedRange: string

  // Data validation
  readonly dvTitle: string
  readonly dvManage: string
  readonly dvAddRule: string
  readonly dvRange: string
  readonly dvType: string
  readonly dvOperator: string
  readonly dvAllowBlank: string
  readonly dvShowWarning: string
  readonly dvRejectInput: string
  readonly dvListRule: string
  readonly dvSelectItem: string

  // Find & Replace
  readonly findReplace: string
  readonly find: string
  readonly replace: string
  readonly replaceAll: string
  readonly caseSensitive: string
  readonly matchWholeCell: string
  readonly findPlaceholder: string
  readonly replacePlaceholder: string
  readonly currentSheet: string
  readonly workbook: string
  readonly findByValue: string
  readonly findFormula: string
  readonly noResult: string

  // Notes
  readonly notePlaceholder: string
  readonly addNote: string
  readonly deleteNote: string
  readonly toggleNote: string

  // Table menu
  readonly table: string
  readonly renameTable: string
  readonly removeTable: string
  readonly tableInsertColLeft: string
  readonly tableInsertColRight: string
  readonly tableDeleteCol: string

  // Formula bar / function helper
  readonly formulaExample: string
  readonly formulaAbout: string
  readonly formulaRequired: string
  readonly formulaOptional: string
  readonly searchFunction: string
  readonly allFunctions: string
  readonly formulaSyntax: string
}

export function buildUniverLocalePack(s: UniverUiStrings): Record<string, unknown> {
  return {
    design: {
      Confirm: { cancel: s.cancel, confirm: s.ok },
      Select: { empty: s.none },
      ColorPicker: { more: s.moreColors, cancel: s.cancel, confirm: s.ok },
    },
    sheets: {
      tabs: { sheet: s.sheet, sheetCopy: s.sheetCopy },
      autoFill: {
        copy: s.autoFillCopy,
        series: s.autoFillSeries,
        formatOnly: s.autoFillFormatOnly,
        noFormat: s.autoFillNoFormat,
      },
      merge: {
        confirm: {
          cancel: s.cancel,
          confirm: s.confirm,
          warning: s.warning,
        },
      },
    },
    'sheets-ui': {
      rightClick: {
        copy: s.copy,
        cut: s.cut,
        paste: s.paste,
        pasteSpecial: s.pasteSpecial,
        pasteValue: s.pasteValue,
        pasteFormat: s.pasteFormat,
        pasteColWidth: s.pasteColWidth,
        pasteBesidesBorder: s.pasteBesidesBorder,
        insert: s.insert,
        insertRow: s.insertRow,
        insertRowBefore: s.insertRowAbove,
        insertRowsAfter: s.insert,
        insertRowsAbove: s.insert,
        insertRowsAfterSuffix: s.insertRowsBelowSuffix,
        insertRowsAboveSuffix: s.insertRowsAboveSuffix,
        insertColumn: s.insertCol,
        insertColumnBefore: s.insertColLeft,
        insertColsLeft: s.insert,
        insertColsRight: s.insert,
        insertColsLeftSuffix: s.insertColsLeftSuffix,
        insertColsRightSuffix: s.insertColsRightSuffix,
        delete: s.delete,
        deleteCell: s.deleteCell,
        insertCell: s.insertCell,
        hide: s.hide,
        showHide: s.unhide,
        deleteSelectedRow: s.deleteSelectedRow,
        deleteSelectedColumn: s.deleteSelectedCol,
        hideSelectedRow: s.hideSelectedRow,
        showHideRow: s.unhideRow,
        rowHeight: s.rowHeight,
        hideSelectedColumn: s.hideSelectedCol,
        showHideColumn: s.unhideCol,
        columnWidth: s.colWidth,
        fitContent: s.fitContent,
        add: s.add,
        confirm: s.confirm,
        clearSelection: s.clear,
        clearContent: s.clearContents,
        clearFormat: s.clearFormats,
        clearAll: s.clearAll,
        freeze: s.freeze,
        freezeFirstCol: s.freezeFirstCol,
        freezeFirstRow: s.freezeFirstRow,
        cancelFreeze: s.cancelFreeze,
        protectRange: s.protectRange,
        editProtectRange: s.editProtectRange,
        textToNumber: s.textToNumber,
      },
      statusbar: {
        sum: s.sum,
        average: s.average,
        min: s.min,
        max: s.max,
        count: s.numCount,
        countA: s.count,
        clickToCopy: s.clickToCopy,
        copied: s.copied,
      },
      sheetConfig: {
        delete: s.delete,
        copy: s.copy,
        rename: s.rename,
        changeColor: s.changeColor,
        hide: s.hide,
        unhide: s.unhide,
        moveLeft: s.moveLeft,
        moveRight: s.moveRight,
        resetColor: s.resetColor,
        cancelText: s.cancel,
        chooseText: s.confirm,
        deleteSheet: s.deleteSheet,
        deleteSheetContent: s.deleteSheetConfirm,
        addProtectSheet: s.protectSheet,
        removeProtectSheet: s.unprotectSheet,
      },
      button: {
        confirm: s.ok,
        cancel: s.cancel,
        close: s.close,
        insert: s.insert,
        prevPage: s.previous,
        nextPage: s.next,
      },
      info: {
        loading: s.loading,
        copy: s.copy,
        rename: s.rename,
        tips: s.rename,
        noName: s.untitled,
        add: s.add,
        nextPage: s.next,
      },
      'data-validation': {
        alert: { ok: s.ok },
        list: { edit: s.edit, dropdown: s.dvSelectItem },
        listMultiple: { dropdown: s.dvSelectItem },
      },
    },
    'sheets-numfmt-ui': {
      info: {
        error: s.error,
        forceStringInfo: s.numberStoredAsText,
      },
    },
    'sheets-filter-ui': {
      toolbar: {
        'smart-toggle-filter-tooltip': s.toggleFilter,
        'clear-filter-criteria': s.clearFilter,
      },
      panel: {
        'clear-filter': s.clearFilter,
        cancel: s.cancel,
        confirm: s.confirm,
        'by-values': s.byValues,
        'by-colors': s.byColors,
        'by-conditions': s.byConditions,
        'filter-by-cell-fill-color': s.filterByFillColor,
        'filter-by-cell-text-color': s.filterByTextColor,
        'search-placeholder': s.searchPlaceholder,
        'select-all': s.selectAll,
        'input-values-placeholder': s.inputValues,
        and: s.and,
        or: s.or,
        empty: s.empty,
      },
      conditions: {
        none: s.none,
        empty: s.isEmpty,
        'not-empty': s.isNotEmpty,
        'text-contains': s.textContains,
        'does-not-contain': s.textNotContains,
        'starts-with': s.startsWith,
        'ends-with': s.endsWith,
        equals: s.equals,
        'greater-than': s.greaterThan,
        'greater-than-or-equal': s.greaterThanOrEqual,
        'less-than': s.lessThan,
        'less-than-or-equal': s.lessThanOrEqual,
        equal: s.equals,
        'not-equal': s.notEqual,
        between: s.between,
        'not-between': s.notBetween,
        custom: s.custom,
      },
    },
    'sheets-sort-ui': {
      general: {
        sort: s.sort,
        'sort-asc': s.sortAsc,
        'sort-desc': s.sortDesc,
        'sort-custom': s.customSort,
        'sort-asc-cur': s.sortAsc,
        'sort-desc-cur': s.sortDesc,
      },
      dialog: {
        'first-row-check': s.firstRowHeader,
        'add-condition': s.addCondition,
        cancel: s.cancel,
        confirm: s.confirm,
      },
    },
    'sheets-conditional-formatting-ui': {
      title: s.cfTitle,
      menu: {
        manageConditionalFormatting: s.cfManage,
        createConditionalFormatting: s.cfCreate,
        clearRangeRules: s.cfClearRange,
        clearWorkSheetRules: s.cfClearSheet,
      },
      panel: {
        createRule: s.cfCreateRule,
        clear: s.removeAll,
        range: s.cfApplyRange,
        submit: s.confirm,
        cancel: s.cancel,
        isNotBottom: s.cfTop,
        isBottom: s.cfBottom,
        workSheet: s.cfEntireSheet,
        selectedRange: s.cfSelectedRange,
      },
      operator: {
        beginsWith: s.startsWith,
        endsWith: s.endsWith,
        containsText: s.textContains,
        notContainsText: s.textNotContains,
        equal: s.equals,
        notEqual: s.notEqual,
        greaterThan: s.greaterThan,
        greaterThanOrEqual: s.greaterThanOrEqual,
        lessThan: s.lessThan,
        lessThanOrEqual: s.lessThanOrEqual,
        between: s.between,
        notBetween: s.notBetween,
      },
      ruleType: {
        highlightCell: s.cfHighlightCell,
        dataBar: s.cfDataBar,
        colorScale: s.cfColorScale,
        formula: s.cfFormula,
        iconSet: s.cfIconSet,
        duplicateValues: s.cfDuplicates,
        uniqueValues: s.cfUnique,
      },
    },
    'sheets-data-validation': {
      operators: {
        between: s.between,
        greaterThan: s.greaterThan,
        greaterThanOrEqual: s.greaterThanOrEqual,
        lessThan: s.lessThan,
        lessThanOrEqual: s.lessThanOrEqual,
        equal: s.equals,
        notEqual: s.notEqual,
        notBetween: s.notBetween,
      },
      list: { name: s.dvListRule },
    },
    'sheets-data-validation-ui': {
      title: s.dvTitle,
      panel: {
        title: s.dvManage,
        addTitle: s.dvAddRule,
        removeAll: s.removeAll,
        add: s.dvAddRule,
        range: s.dvRange,
        type: s.dvType,
        operator: s.dvOperator,
        removeRule: s.remove,
        done: s.done,
        showWarning: s.dvShowWarning,
        rejectInput: s.dvRejectInput,
        allowBlank: s.dvAllowBlank,
      },
      alert: { title: s.error, ok: s.ok },
    },
    'find-replace': {
      toolbar: s.findReplace,
      dialog: {
        title: s.find,
        find: s.find,
        replace: s.replace,
        'replace-all': s.replaceAll,
        'case-sensitive': s.caseSensitive,
        'find-placeholder': s.findPlaceholder,
        'replace-placeholder': s.replacePlaceholder,
        'match-the-whole-cell': s.matchWholeCell,
        'find-scope': {
          'current-sheet': s.currentSheet,
          workbook: s.workbook,
        },
        'find-by': {
          value: s.findByValue,
          formula: s.findFormula,
        },
        'no-result': s.noResult,
      },
      button: { confirm: s.ok, cancel: s.cancel },
    },
    'sheets-note-ui': {
      note: { placeholder: s.notePlaceholder },
      rightClick: {
        addNote: s.addNote,
        deleteNote: s.deleteNote,
        toggleNote: s.toggleNote,
      },
    },
    'sheets-table-ui': {
      title: s.table,
      rename: s.renameTable,
      removeTable: s.removeTable,
      cancel: s.cancel,
      confirm: s.confirm,
      columnMenu: {
        'insert-left': s.tableInsertColLeft,
        'insert-right': s.tableInsertColRight,
        delete: s.tableDeleteCol,
      },
      sort: { 'sort-asc': s.sortAsc, 'sort-desc': s.sortDesc },
      filter: {
        'by-values': s.byValues,
        'by-conditions': s.byConditions,
        'clear-filter': s.clearFilter,
        cancel: s.cancel,
        confirm: s.confirm,
        'search-placeholder': s.searchPlaceholder,
        'select-all': s.selectAll,
      },
    },
    'sheets-formula-ui': {
      prompt: {
        helpExample: s.formulaExample,
        helpAbstract: s.formulaAbout,
        required: s.formulaRequired,
        optional: s.formulaOptional,
      },
      moreFunctions: {
        confirm: s.confirm,
        prev: s.previous,
        next: s.next,
        searchFunctionPlaceholder: s.searchFunction,
        allFunctions: s.allFunctions,
        syntax: s.formulaSyntax,
      },
    },
  }
}
