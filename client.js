/**
 * dsh-excel-limited-editor — browser half.
 *
 * Registers a document renderer for `.xlsx` in the right Sidebar's preview tab.
 * The body reads cells through the Host's surgical xlsx sidecar, edits existing
 * text/number cells, saves with a version guard, and hands the saved workbook
 * to dsh-data-console through its authenticated open route and a window event.
 */
window.__ModuleLoader__.load({
  id: 'dsh-excel-limited-editor',
  factory(require) {
    const React = require('react');
    const h = React.createElement;
    const { useCallback, useEffect, useMemo, useRef, useState } = React;

    const RENDERER_ID = 'dsh-excel-limited-editor';
    const NS = 'excelLimitedEditor';
    const API = '/excel-edit/api';
    const FILE_PREFIX = 'dsh-resource://file/';
    const DATA_CONSOLE_OPEN = '/api/data-console/open';
    const DATA_CONSOLE_EVENT = 'dsh-data-console:open';
    const UNRESTRICTED_KINDS = new Set(['formula', 'date', 'boolean', 'error']);

    const ZH = {
      'renderer.title': 'XLSX 受限编辑',
      'action.refresh': '刷新',
      'action.save': '保存',
      'action.saveAs': '另存为',
      'action.cancel': '取消',
      'action.openDataConsole': '在数据台打开',
      'action.sendSelection': '发送选区到数据台',
      'selection.label': '选区',
      'selection.none': '先拖选一块连续区域',
      'selection.size': '{range} · {rows} 行 × {cols} 列',
      'selection.all': '全选',
      'selection.multi': '{count} 个区域',
      'selection.clear': '清除选区',
      'selection.remove': '移除这个区域',
      'selection.activate': '切换到这个区域',
      'send.title': '发送选区到数据台',
      'send.header': '首行作为列名',
      'send.mode': '多选区处理方式',
      'send.modeSeparate': '各自成为独立数据集',
      'send.modeAppend': '纵向追加到工作集',
      'send.name': '数据集名称',
      'send.send': '发送',
      'send.noRows': '选区里没有可发送的数据行。',
      'send.noSelection': '请先拖选一个连续区域。',
      'status.selectionSent': '选区已发送到数据台。',
      'mode.restricted': '受限',
      'mode.unrestricted': '无限制',
      'status.modeRestrictedHint': '受限模式：公式、日期、布尔、错误和富文本只读；只改文本/数字单元格。',
      'status.modeUnrestrictedHint': '无限制模式：可编辑公式、日期、布尔、错误和富文本；仍不能增删行列、改样式或改合并区域。',
      'saveAs.title': '另存为副本',
      'saveAs.hint': '目标路径：相对原文件目录，或绝对路径；不会修改原文件。',
      'saveAs.suffix': '副本',
      'saveAs.error': '另存失败',
      'status.unsaved': '未保存 {count} 处',
      'status.noChanges': '无改动',
      'status.reading': '读取中…',
      'status.saved': '已保存 {count} 处修改',
      'status.savedAs': '已另存为 {path}（原文件未修改）',
      'status.restored': '已恢复 {count} 处未保存修改',
      'status.outsideWorkspace': '工作区外',
      'status.dataConsoleOpened': '已在数据台打开；可继续做画像、SQL、图表或导出。',
      'status.saveFirst': '请先保存，再在数据台打开。',
      'status.formulaWarning': '工作簿含公式；数据台读取的是上次保存的缓存值，公式依赖本次修改时请先在 Excel 中重算。',
      'formula.banner': '工作簿含公式：数据台读取缓存值；修改输入单元格后，请先在 Excel 中重算并保存。',
      'footer.stats': '可编辑 {editable} / 共 {cells} 个单元格 · 只改值，不改工作表、样式和合并区域',
      'diff.title': '本次保存的改动',
      'label.cell': '{ref}',
      'empty.text': '（空）',
      'error.address': '无法解析这个文件的地址',
      'error.http': '请求失败（HTTP {status}）',
      'error.conflict': '文件已在磁盘上变化，请先刷新。',
      'error.conflictHint': '（点击「刷新」载入磁盘上的版本）',
      'error.save-busy': '这个文件正在保存，请稍候。',
      'error.formula': '公式单元格是只读的；请先复制成值再修改。',
      'error.merged-cell': '合并区域只有左上角单元格可编辑。',
      'error.rich-text': '富文本单元格是只读的。',
      'error.date-cell': '日期单元格是只读的；请先在 Excel 中改成文本或数字。',
      'error.unsupported-type': '这个单元格的类型暂不支持编辑。',
      'error.sheet-protected': '工作表被保护；请先在 Excel 中取消保护。',
      'error.shared-formula': '共享/数组公式单元格是只读的；请先在 Excel 中拆分公式。',
      'error.unrestricted-only': '这个单元格需要在「无限制」模式下编辑。',
      'error.invalid-date': '日期格式应为 YYYY-MM-DD 或 YYYY-MM-DD HH:MM:SS。',
      'error.invalid-boolean': '布尔单元格只接受 TRUE/FALSE 或 1/0。',
      'error.invalid-error': '错误单元格只接受 Excel 错误值，如 #DIV/0!。',
      'error.invalid-formula': '公式不能为空。',
      'error.empty-cell': '空单元格不在此编辑器的范围内；请先在 Excel 中填入。',
      'error.invalid-number': '这个单元格是数字类型，请输入有效数字。',
      'error.control-character': '文字里不能包含控制字符。',
      'error.outside-view': '这个单元格超出了当前显示范围。',
      'error.too-large': '工作簿太大，超出了这个编辑器支持的范围。',
      'error.too-many-cells': '工作簿可见单元格太多，超出了这个编辑器支持的范围。',
      'error.not-xlsx': '这个文件不是可读取的 .xlsx。',
      'error.file-locked': '文件正被 Excel/WPS 占用，请关闭后重试。',
      'error.write-denied': '无法写入这个文件（目录权限或文件被占用）。',
      'error.target-exists': '目标文件已存在。',
      'error.same-path': '目标路径不能与原文件相同。',
      'error.target-missing': '目标目录不存在。',
      'error.unknown-sheet': '工作表不存在，请刷新。',
      'error.python-missing': '找不到 Python 解释器；请设置 DSH_EXCEL_EDITOR_PYTHON。',
      'error.data-console-missing': '没有找到 dsh-data-console；安装后即可一键分析。',
      'error.SCHEMA_MISMATCH': '选区列名/顺序与当前工作集不一致；请改用独立数据集，或让选区列保持一致。',
      'error.unknown': '操作失败。',
      'reason.formula': '公式单元格',
      'reason.merged-cell': '合并区域（非左上角）',
      'reason.rich-text': '富文本',
      'reason.date-cell': '日期单元格',
      'reason.unsupported-type': '暂不支持的类型',
      'reason.sheet-protected': '工作表受保护',
      'reason.shared-formula': '共享/数组公式',
      'reason.empty-cell': '空单元格',
      'saveAs.suffix': '副本',
    };

    const EN = {
      'renderer.title': 'XLSX restricted editor',
      'action.refresh': 'Refresh',
      'action.save': 'Save',
      'action.saveAs': 'Save As',
      'action.cancel': 'Cancel',
      'action.openDataConsole': 'Open in Data Console',
      'action.sendSelection': 'Send selection',
      'selection.label': 'Selection',
      'selection.none': 'Drag over a continuous range first',
      'selection.size': '{range} · {rows} rows × {cols} columns',
      'selection.all': 'Select all',
      'selection.multi': '{count} ranges',
      'selection.clear': 'Clear selection',
      'selection.remove': 'Remove this range',
      'selection.activate': 'Activate this range',
      'send.title': 'Send selection to Data Console',
      'send.header': 'Use first row as column names',
      'send.mode': 'Multi-selection handling',
      'send.modeSeparate': 'Separate dataset',
      'send.modeAppend': 'Append to worktable',
      'send.name': 'Dataset name',
      'send.send': 'Send',
      'send.noRows': 'The selection has no data rows to send.',
      'send.noSelection': 'Select a continuous range first.',
      'status.selectionSent': 'The selection was sent to Data Console.',
      'mode.restricted': 'Restricted',
      'mode.unrestricted': 'Unlimited',
      'status.modeRestrictedHint': 'Restricted mode: formulas, dates, booleans, errors and rich text are read-only; only text/number cells change.',
      'status.modeUnrestrictedHint': 'Unlimited mode: formulas, dates, booleans, errors and rich text become editable; rows, columns, styles and merges still cannot change.',
      'saveAs.title': 'Save a copy as',
      'saveAs.hint': 'Target path: relative to the source folder, or absolute; the original is not modified.',
      'saveAs.suffix': 'copy',
      'saveAs.error': 'Save As failed',
      'status.unsaved': '{count} unsaved',
      'status.noChanges': 'No changes',
      'status.reading': 'Reading…',
      'status.saved': 'Saved {count} change(s)',
      'status.savedAs': 'Saved a copy as {path} (the original is unchanged)',
      'status.restored': 'Restored {count} unsaved change(s)',
      'status.outsideWorkspace': 'Outside workspace',
      'status.dataConsoleOpened': 'Opened in Data Console; profile, query, chart or export it there.',
      'status.saveFirst': 'Save the workbook before opening it in Data Console.',
      'status.formulaWarning': 'This workbook has formulas. Data Console reads the cached results from the last save; recalculate in Excel first if a formula depends on your edits.',
      'formula.banner': 'This workbook has formulas: Data Console reads cached results. Recalculate and save in Excel after changing an input cell.',
      'footer.stats': 'Editable {editable} / {cells} cells · values only; sheets, styles and merges stay untouched',
      'diff.title': 'Saved changes',
      'label.cell': '{ref}',
      'empty.text': '(empty)',
      'error.address': 'Cannot parse this file address',
      'error.http': 'Request failed (HTTP {status})',
      'error.conflict': 'The file changed on disk; refresh before saving.',
      'error.conflictHint': '(click Refresh to load the version on disk)',
      'error.save-busy': 'Another save is running for this file; try again shortly.',
      'error.formula': 'Formula cells are read-only; copy the value first.',
      'error.merged-cell': 'Only the top-left cell of a merged range is editable.',
      'error.rich-text': 'Rich-text cells are read-only.',
      'error.date-cell': 'Date cells are read-only; convert them to text or a number in Excel first.',
      'error.unsupported-type': 'This cell type is not editable yet.',
      'error.sheet-protected': 'The worksheet is protected; unprotect it in Excel first.',
      'error.shared-formula': 'Shared/array formula cells are read-only; split the formula in Excel first.',
      'error.unrestricted-only': 'This cell needs Unlimited mode.',
      'error.invalid-date': 'Use YYYY-MM-DD or YYYY-MM-DD HH:MM:SS.',
      'error.invalid-boolean': 'Boolean cells accept TRUE/FALSE or 1/0.',
      'error.invalid-error': 'Error cells accept an Excel error such as #DIV/0!.',
      'error.invalid-formula': 'A formula cannot be empty.',
      'error.empty-cell': 'Empty cells are outside this editor; fill them in Excel first.',
      'error.invalid-number': 'This cell is numeric; enter a valid number.',
      'error.control-character': 'Text cannot contain control characters.',
      'error.outside-view': 'This cell is outside the rows/columns shown here.',
      'error.too-large': 'The workbook is larger than this editor supports.',
      'error.too-many-cells': 'The workbook has too many visible cells for this editor.',
      'error.not-xlsx': 'This file is not a readable .xlsx workbook.',
      'error.file-locked': 'Excel/WPS is holding the file open; close it and retry.',
      'error.write-denied': 'The file could not be written (permissions or lock).',
      'error.target-exists': 'The target file already exists.',
      'error.same-path': 'The target must differ from the source file.',
      'error.target-missing': 'The target directory does not exist.',
      'error.unknown-sheet': 'The worksheet no longer exists; refresh.',
      'error.python-missing': 'No Python interpreter found; set DSH_EXCEL_EDITOR_PYTHON.',
      'error.data-console-missing': 'dsh-data-console was not found; install it to analyze the file here.',
      'error.SCHEMA_MISMATCH': 'The selection columns do not match the current worktable; send it as a separate dataset or keep the columns aligned.',
      'error.unknown': 'The operation failed.',
      'reason.formula': 'formula cell',
      'reason.merged-cell': 'merged range (not the top-left cell)',
      'reason.rich-text': 'rich text',
      'reason.date-cell': 'date cell',
      'reason.unsupported-type': 'unsupported type',
      'reason.sheet-protected': 'protected worksheet',
      'reason.shared-formula': 'shared/array formula',
      'reason.empty-cell': 'empty cell',
      'saveAs.suffix': 'copy',
    };

    let locale = null;

    /** Unsaved edits per document address, kept while the panel switches files. */
    const unsavedByKey = new Map();

    function useLocaleRevision() {
      const [revision, setRevision] = useState(0);
      useEffect(() => {
        if (!locale) return undefined;
        return locale.subscribe(() => setRevision(value => value + 1));
      }, []);
      return revision;
    }

    function translate(key, params) {
      return locale ? locale.t(key, params) : key;
    }

    /** Read a `dsh-resource://file/session/<id>/<path>` address into its two parts. */
    function parseAddress(address) {
      if (typeof address !== 'string' || !address.startsWith(FILE_PREFIX)) return null;
      const rest = address.slice(FILE_PREFIX.length);
      const scopeEnd = rest.indexOf('/');
      if (scopeEnd < 0 || rest.slice(0, scopeEnd) !== 'session') return null;
      const tail = rest.slice(scopeEnd + 1);
      const idEnd = tail.indexOf('/');
      if (idEnd <= 0) return null;
      try {
        const sessionId = decodeURIComponent(tail.slice(0, idEnd));
        const filePath = tail.slice(idEnd + 1).split('/').map(decodeURIComponent).join('/');
        if (sessionId === '' || filePath === '') return null;
        return { sessionId, path: filePath };
      } catch {
        return null;
      }
    }

    async function callApi(action, payload) {
      const response = await fetch(`${API}/${action}`, {
        method: 'POST',
        headers: { 'content-type': 'application/json' },
        body: JSON.stringify(payload),
        credentials: 'same-origin',
      });
      let data = null;
      try {
        data = await response.json();
      } catch {
        data = null;
      }
      if (!response.ok || data === null || data.ok !== true) {
        const error = (data && data.error) || {};
        const failure = new Error(error.message || translate('error.http', { status: response.status }));
        failure.code = error.code || `http-${response.status}`;
        failure.status = response.status;
        throw failure;
      }
      return data;
    }

    function isAbsolutePath(value) {
      return /^[A-Za-z]:[\\/]/u.test(value) || value.startsWith('/');
    }

    function cellKey(sheet, ref) {
      return `${sheet}\u0000${ref}`;
    }

    function columnName(index) {
      let value = index + 1;
      let letters = '';
      while (value > 0) {
        const remainder = (value - 1) % 26;
        letters = String.fromCharCode(65 + remainder) + letters;
        value = Math.floor((value - 1) / 26);
      }
      return letters;
    }

    function reasonText(reason) {
      if (typeof reason !== 'string' || reason === '') return '';
      const key = `reason.${reason}`;
      const text = translate(key);
      return text === key ? reason : text;
    }

    function localizedError(failure) {
      if (!failure) return '';
      const key = `error.${failure.code}`;
      const text = translate(key);
      return text === key ? failure.message : text;
    }

    /** Suggest a sibling path for Save As: "<name> (copy).xlsx". */
    function copySuggestionPath(filePath) {
      const slash = Math.max(filePath.lastIndexOf('/'), filePath.lastIndexOf('\\'));
      const directory = filePath.slice(0, slash + 1);
      const name = filePath.slice(slash + 1);
      const dot = name.toLowerCase().lastIndexOf('.xlsx');
      const stem = dot > 0 ? name.slice(0, dot) : name;
      const extension = dot > 0 ? name.slice(dot) : '';
      return `${directory}${stem} (${translate('saveAs.suffix')})${extension}`;
    }

    function copySuggestionName(filePath) {
      const suggestion = copySuggestionPath(filePath);
      const slash = Math.max(suggestion.lastIndexOf('/'), suggestion.lastIndexOf('\\'));
      return suggestion.slice(slash + 1);
    }

    const styles = {
      root: {
        display: 'flex', flexDirection: 'column', height: '100%', minHeight: 0,
        fontSize: 13, color: 'inherit', position: 'relative',
      },
      toolbar: {
        display: 'flex', alignItems: 'center', gap: 8, padding: '6px 10px',
        borderBottom: '1px solid rgba(127,127,127,0.25)', flex: '0 0 auto', flexWrap: 'wrap',
      },
      meta: { display: 'flex', flexDirection: 'column', gap: 1, minWidth: 0, flex: '1 1 auto' },
      path: { fontWeight: 600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' },
      state: { fontSize: 11, opacity: 0.65 },
      actions: { display: 'flex', gap: 6, flex: '0 0 auto', flexWrap: 'wrap' },
      button: {
        background: 'transparent', color: 'inherit', border: '1px solid rgba(127,127,127,0.35)',
        borderRadius: 6, padding: '3px 10px', fontSize: 12, cursor: 'pointer',
      },
      primary: {
        background: 'transparent', color: 'inherit', border: '1px solid currentColor',
        borderRadius: 6, padding: '3px 12px', fontSize: 12, fontWeight: 600, cursor: 'pointer',
      },
      error: { padding: '6px 10px', fontSize: 12, color: 'var(--dsw-alias-label-error, #c0392b)', background: 'rgba(192,57,43,0.08)', flex: '0 0 auto' },
      notice: { padding: '6px 10px', fontSize: 12, background: 'rgba(127,127,127,0.12)', flex: '0 0 auto' },
      tabs: { display: 'flex', gap: 4, padding: '4px 8px', overflowX: 'auto', borderBottom: '1px solid rgba(127,127,127,0.2)', flex: '0 0 auto' },
      tab: { background: 'transparent', color: 'inherit', border: '1px solid transparent', borderRadius: 5, padding: '2px 9px', fontSize: 12, cursor: 'pointer', opacity: 0.7, whiteSpace: 'nowrap' },
      tabActive: { background: 'rgba(127,127,127,0.18)', border: '1px solid rgba(127,127,127,0.3)', color: 'inherit', borderRadius: 5, padding: '2px 9px', fontSize: 12, cursor: 'pointer', fontWeight: 600, whiteSpace: 'nowrap' },
      formula: { display: 'flex', alignItems: 'center', gap: 6, padding: '4px 8px', borderBottom: '1px solid rgba(127,127,127,0.2)', flex: '0 0 auto' },
      formulaRef: { fontSize: 12, fontWeight: 600, minWidth: 52, opacity: 0.8 },
      formulaInput: { flex: '1 1 auto', font: 'inherit', fontSize: 12, padding: '3px 6px', border: '1px solid rgba(127,127,127,0.3)', borderRadius: 4, background: 'transparent', color: 'inherit' },
      grid: { flex: '1 1 auto', minHeight: 0, overflow: 'auto', padding: 8 },
      table: { borderCollapse: 'separate', borderSpacing: 0, fontSize: 12, tableLayout: 'fixed' },
      corner: { position: 'sticky', top: 0, left: 0, zIndex: 3, background: 'rgba(127,127,127,0.14)', border: '1px solid rgba(127,127,127,0.22)', padding: '2px 6px', minWidth: 34 },
      column: { position: 'sticky', top: 0, zIndex: 2, background: 'rgba(127,127,127,0.14)', border: '1px solid rgba(127,127,127,0.22)', padding: '2px 6px', fontWeight: 600, textAlign: 'center' },
      rowNumber: { position: 'sticky', left: 0, zIndex: 1, background: 'rgba(127,127,127,0.12)', border: '1px solid rgba(127,127,127,0.22)', padding: '2px 6px', textAlign: 'right', opacity: 0.75, minWidth: 34 },
      cell: { border: '1px solid rgba(127,127,127,0.18)', padding: '2px 5px', minHeight: 20, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', cursor: 'cell', verticalAlign: 'top' },
      cellLocked: { cursor: 'not-allowed', opacity: 0.55 },
      cellSelected: { outline: '2px solid rgba(64,128,255,0.7)', outlineOffset: -2 },
      cellInRange: { background: 'rgba(64,128,255,0.14)' },
      headerSelected: { background: 'rgba(64,128,255,0.22)' },
      chips: {
        display: 'flex', gap: 6, alignItems: 'center', flexWrap: 'wrap',
        padding: '6px 10px', borderBottom: '1px solid rgba(127,127,127,0.22)', flex: '0 0 auto',
      },
      chip: {
        display: 'inline-flex', alignItems: 'center', gap: 4, maxWidth: 240,
        padding: '2px 6px', borderRadius: 10, border: '1px solid rgba(64,128,255,0.35)',
        background: 'rgba(64,128,255,0.10)', color: 'inherit', fontSize: 11, cursor: 'pointer',
      },
      chipActive: {
        display: 'inline-flex', alignItems: 'center', gap: 4, maxWidth: 240,
        padding: '2px 6px', borderRadius: 10, border: '1px solid rgba(64,128,255,0.8)',
        background: 'rgba(64,128,255,0.22)', color: 'inherit', fontSize: 11, cursor: 'pointer', fontWeight: 600,
      },
      chipRemove: { border: 0, background: 'transparent', color: 'inherit', cursor: 'pointer', padding: 0, fontSize: 12 },
      sendPanel: {
        padding: '10px 12px', display: 'flex', flexDirection: 'column', gap: 8,
        borderBottom: '1px solid rgba(64,128,255,0.35)', background: 'rgba(64,128,255,0.06)',
        flex: '0 0 auto',
      },
      sendTitle: { fontSize: 13, fontWeight: 600 },
      sendRow: { display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap', fontSize: 12 },
      sendHint: { fontSize: 11, opacity: 0.65 },
      cellDirty: { background: 'rgba(201,138,0,0.18)' },
      cellInput: { width: '100%', boxSizing: 'border-box', font: 'inherit', fontSize: 12, padding: 0, border: 0, outline: 'none', background: 'transparent', color: 'inherit' },
      footer: { padding: '5px 10px', fontSize: 11, opacity: 0.6, borderTop: '1px solid rgba(127,127,127,0.2)', flex: '0 0 auto' },
      diff: { padding: '6px 10px', borderTop: '1px solid rgba(127,127,127,0.2)', flex: '0 0 auto', maxHeight: 150, overflow: 'auto' },
      diffTitle: { fontSize: 11, opacity: 0.6, marginBottom: 4 },
      diffRow: { fontSize: 12, marginBottom: 4 },
      diffLabel: { fontSize: 11, opacity: 0.55 },
      diffBefore: { color: 'var(--dsw-alias-label-error, #c0392b)', textDecoration: 'line-through' },
      diffAfter: { color: '#1e8449' },
      loading: { padding: 14, opacity: 0.7 },
      formulaBanner: {
        padding: '6px 10px', fontSize: 12, background: 'rgba(201,138,0,0.14)',
        borderBottom: '1px solid rgba(201,138,0,0.35)', flex: '0 0 auto',
      },
      modeBanner: {
        padding: '6px 10px', fontSize: 12, background: 'rgba(64,128,255,0.10)',
        borderBottom: '1px solid rgba(64,128,255,0.3)', flex: '0 0 auto',
      },
      segmented: {
        display: 'flex', border: '1px solid rgba(127,127,127,0.35)', borderRadius: 6,
        overflow: 'hidden', flex: '0 0 auto',
      },
      segment: {
        background: 'transparent', color: 'inherit', border: 0, padding: '3px 9px',
        fontSize: 12, cursor: 'pointer', opacity: 0.7,
      },
      segmentActive: {
        background: 'rgba(127,127,127,0.2)', color: 'inherit', border: 0, padding: '3px 9px',
        fontSize: 12, cursor: 'pointer', fontWeight: 600,
      },
      saveAs: {
        padding: '8px 10px', display: 'flex', flexDirection: 'column', gap: 6,
        borderBottom: '1px solid rgba(127,127,127,0.25)', flex: '0 0 auto',
      },
      saveAsHint: { fontSize: 11, opacity: 0.6 },
      saveAsRow: { display: 'flex', flexDirection: 'column', gap: 6 },
      saveAsInput: {
        width: '100%', boxSizing: 'border-box', font: 'inherit', fontSize: 12,
        padding: '4px 6px', border: '1px solid rgba(127,127,127,0.3)', borderRadius: 4,
        background: 'transparent', color: 'inherit',
      },
      saveAsError: { fontSize: 12, color: 'var(--dsw-alias-label-error, #c0392b)' },
    };

    function EditorBody(props) {
      useLocaleRevision();
      const content = props && props.content;
      const target = useMemo(() => parseAddress(props && props.resourceAddress), [props && props.resourceAddress]);
      const outside = target !== null && isAbsolutePath(target.path);
      const revision = content && content.kind === 'renderer' ? content.revision : 0;
      const key = target ? `${target.sessionId}\u0000${target.path}` : '';

      const [workbook, setWorkbook] = useState(null);
      const [version, setVersion] = useState('');
      const [absolutePath, setAbsolutePath] = useState('');
      const [sheetIndex, setSheetIndex] = useState(0);
      const [edits, setEdits] = useState({});
      const editsRef = useRef({});
      editsRef.current = edits;
      const [selected, setSelected] = useState(null);
      const [range, setRange] = useState(null);
      const [extraRanges, setExtraRanges] = useState([]);
      const [dragging, setDragging] = useState(false);
      const [sendPanel, setSendPanel] = useState(null);
      const [editing, setEditing] = useState(null);
      const [formulaValue, setFormulaValue] = useState('');
      const [error, setError] = useState(null);
      const [notice, setNotice] = useState(null);
      const [busy, setBusy] = useState(false);
      const [lastDiff, setLastDiff] = useState(null);
      const [saveAs, setSaveAs] = useState(null);
      const [mode, setMode] = useState('restricted');

      const contentRef = useRef(content);
      contentRef.current = content;
      const targetRef = useRef(target);
      targetRef.current = target;
      const readSequence = useRef(0);
      const reported = useRef({ revision: -1, ended: false });

      const sheet = workbook && workbook.sheets[sheetIndex] ? workbook.sheets[sheetIndex] : null;
      const dirtyCount = Object.keys(edits).length;

      const canEdit = useCallback(cell => Boolean(cell && (cell.editable
        || (mode === 'unrestricted' && cell.unrestricted))), [mode]);

      const kindOf = useCallback(cell => (cell && cell.type ? cell.type
        : (cell && cell.kind === 'number' ? 'number' : 'text')), []);

      const inputValueOf = useCallback(cell => {
        if (!cell) return '';
        const edit = edits[cellKey(sheet ? sheet.name : '', cell.ref)];
        if (edit) return edit.text;
        if (typeof cell.editText === 'string') return cell.editText;
        return cell.text;
      }, [edits, sheet]);

      const rangeBoundsOf = useCallback((selection, currentSheet) => {
        if (!selection || !currentSheet) return null;
        const top = Math.min(selection.anchorRow, selection.focusRow);
        const bottom = Math.max(selection.anchorRow, selection.focusRow);
        const left = Math.min(selection.anchorCol, selection.focusCol);
        const right = Math.max(selection.anchorCol, selection.focusCol);
        return { top, bottom, left, right, rows: bottom - top + 1, cols: right - left + 1 };
      }, []);

      const load = useCallback(async () => {
        const current = targetRef.current;
        const owner = contentRef.current;
        if (!current) {
          setError(new Error(translate('error.address')));
          return;
        }
        const sequence = readSequence.current + 1;
        readSequence.current = sequence;
        setBusy(true);
        setError(null);
        try {
          const result = await callApi('read', { sessionId: current.sessionId, path: current.path });
          if (sequence !== readSequence.current) return;
          setWorkbook({ ...result.workbook, stats: result.stats });
          setVersion(result.version);
          setAbsolutePath(result.absolutePath || '');
          setSheetIndex(result.workbook.active || 0);
          setSelected(null);
          setRange(null);
          setExtraRanges([]);
          setDragging(false);
          setSendPanel(null);
          setEditing(null);
          setFormulaValue('');
          setSaveAs(null);
          setMode('restricted');
          if (owner && owner.kind === 'renderer' && reported.current.revision !== owner.revision) {
            reported.current = { revision: owner.revision, ended: true };
            owner.loaded(result.version);
          }
        } catch (failure) {
          if (sequence !== readSequence.current) return;
          setError(failure);
          if (owner && owner.kind === 'renderer' && reported.current.revision !== owner.revision) {
            reported.current = { revision: owner.revision, ended: true };
            owner.failed();
          }
        } finally {
          if (sequence === readSequence.current) setBusy(false);
        }
      }, [key]);

      useEffect(() => {
        void load();
      }, [key, revision, load]);

      useEffect(() => {
        if (!dragging) return undefined;
        const stop = () => setDragging(false);
        window.addEventListener('mouseup', stop);
        return () => window.removeEventListener('mouseup', stop);
      }, [dragging]);

      // Keep unsaved edits per document address while the panel switches files.
      const previousKey = useRef(null);
      useEffect(() => {
        const prior = previousKey.current;
        if (prior !== null && prior !== key) {
          const currentEdits = editsRef.current;
          if (Object.keys(currentEdits).length > 0) unsavedByKey.set(prior, currentEdits);
          else unsavedByKey.delete(prior);
        }
        previousKey.current = key;
        const saved = key === '' ? undefined : unsavedByKey.get(key);
        if (saved && Object.keys(saved).length > 0) {
          setEdits(saved);
          setNotice(translate('status.restored', { count: Object.keys(saved).length }));
        }
        return () => {
          if (previousKey.current !== null) {
            const currentEdits = editsRef.current;
            if (Object.keys(currentEdits).length > 0) unsavedByKey.set(previousKey.current, currentEdits);
            else unsavedByKey.delete(previousKey.current);
          }
        };
      }, [key]);

      const cellAt = useCallback((sheetName, row, column) => {
        if (!workbook) return null;
        const found = workbook.sheets.find(item => item.name === sheetName);
        if (!found || !found.rows[row]) return null;
        return found.rows[row][column] || null;
      }, [workbook]);

      const selectCell = useCallback((row, column, extend = false) => {
        if (!sheet) return;
        const cell = sheet.rows[row] ? sheet.rows[row][column] : null;
        if (!cell) return;
        setSelected({ row, column, ref: cell.ref });
        if (!extend) setExtraRanges([]);
        setRange(current => {
          if (extend && current) return { ...current, focusRow: row, focusCol: column };
          return { anchorRow: row, anchorCol: column, focusRow: row, focusCol: column, mode: 'cells' };
        });
        setFormulaValue(inputValueOf(cell));
      }, [inputValueOf, sheet]);

      const beginRange = useCallback((row, column, extend, additive = false) => {
        if (!sheet) return;
        const cell = sheet.rows[row] ? sheet.rows[row][column] : null;
        setDragging(true);
        if (additive && !extend && range) {
          setExtraRanges(current => [...current, range]);
        } else if (!extend && !additive) {
          setExtraRanges([]);
        }
        setRange(current => {
          if (extend && current) return { ...current, focusRow: row, focusCol: column };
          return { anchorRow: row, anchorCol: column, focusRow: row, focusCol: column, mode: 'cells' };
        });
        if (cell) {
          setSelected({ row, column, ref: cell.ref });
          setFormulaValue(inputValueOf(cell));
        } else {
          setSelected(null);
          setFormulaValue('');
        }
      }, [inputValueOf, range, sheet]);

      const extendRange = useCallback((row, column) => {
        if (!sheet) return;
        const cell = sheet.rows[row] ? sheet.rows[row][column] : null;
        setRange(current => {
          if (!current) return { anchorRow: row, anchorCol: column, focusRow: row, focusCol: column, mode: 'cells' };
          return { ...current, focusRow: row, focusCol: column };
        });
        if (cell) {
          setSelected({ row, column, ref: cell.ref });
          setFormulaValue(inputValueOf(cell));
        } else {
          setSelected(null);
          setFormulaValue('');
        }
      }, [inputValueOf, sheet]);

      const selectRow = useCallback((row, extend = false, additive = false) => {
        if (!sheet || row < 0 || row >= sheet.rowCount) return;
        const anchor = extend && range ? range.anchorRow : row;
        if (additive && !extend && range) setExtraRanges(current => [...current, range]);
        else if (!extend && !additive) setExtraRanges([]);
        setRange({ anchorRow: anchor, anchorCol: 0, focusRow: row, focusCol: sheet.colCount - 1, mode: 'rows' });
        setSelected({ row, column: 0, ref: `${columnName(0)}${row + 1}` });
        setFormulaValue('');
      }, [range, sheet]);

      const selectColumn = useCallback((column, extend = false, additive = false) => {
        if (!sheet || column < 0 || column >= sheet.colCount) return;
        const anchor = extend && range ? range.anchorCol : column;
        if (additive && !extend && range) setExtraRanges(current => [...current, range]);
        else if (!extend && !additive) setExtraRanges([]);
        setRange({ anchorRow: 0, anchorCol: anchor, focusRow: sheet.rowCount - 1, focusCol: column, mode: 'cols' });
        setSelected({ row: 0, column, ref: `${columnName(column)}1` });
        setFormulaValue('');
      }, [range, sheet]);

      const selectAll = useCallback(() => {
        if (!sheet) return;
        setRange({ anchorRow: 0, anchorCol: 0, focusRow: sheet.rowCount - 1, focusCol: sheet.colCount - 1, mode: 'all' });
        setExtraRanges([]);
        setSelected(null);
        setFormulaValue('');
      }, [sheet]);

      const activateRange = useCallback(index => {
        const ranges = range ? [range, ...extraRanges] : extraRanges;
        const target = ranges[index];
        if (!target) return;
        setRange(target);
        setExtraRanges(ranges.filter((_item, itemIndex) => itemIndex !== index));
        const bounds = rangeBoundsOf(target, sheet);
        if (bounds) {
          const cell = sheet && sheet.rows[bounds.top] ? sheet.rows[bounds.top][bounds.left] : null;
          setSelected(cell ? { row: bounds.top, column: bounds.left, ref: cell.ref } : null);
          setFormulaValue(cell ? inputValueOf(cell) : '');
        }
      }, [extraRanges, inputValueOf, range, rangeBoundsOf, sheet]);

      const removeRange = useCallback(index => {
        const ranges = (range ? [range, ...extraRanges] : extraRanges)
          .filter((_item, itemIndex) => itemIndex !== index);
        setRange(ranges[0] ?? null);
        setExtraRanges(ranges.slice(1));
        setSelected(null);
        setFormulaValue('');
      }, [extraRanges, range]);

      const clearRanges = useCallback(() => {
        setRange(null);
        setExtraRanges([]);
        setSelected(null);
        setFormulaValue('');
      }, []);

      const rangeLabelOf = useCallback(bounds => {
        if (!bounds) return translate('selection.none');
        return translate('selection.size', {
          range: `${columnName(bounds.left)}${bounds.top + 1}:${columnName(bounds.right)}${bounds.bottom + 1}`,
          rows: bounds.rows,
          cols: bounds.cols,
        });
      }, []);

      const selectionLabel = useCallback(() => {
        const ranges = range ? [range, ...extraRanges] : extraRanges;
        if (ranges.length === 0) return translate('selection.none');
        if (ranges.length === 1) return rangeLabelOf(rangeBoundsOf(ranges[0], sheet));
        return translate('selection.multi', { count: ranges.length });
      }, [extraRanges, range, rangeBoundsOf, rangeLabelOf, sheet]);

      const buildSelection = useCallback(headers => {
        const ranges = range ? [range, ...extraRanges] : extraRanges;
        if (!sheet || ranges.length === 0) return null;
        const headerAt = index => Array.isArray(headers) ? headers[index] === true : headers === true;
        const cellText = (row, column) => {
          const cell = sheet.rows[row] ? sheet.rows[row][column] : null;
          if (!cell) return '';
          const edit = edits[cellKey(sheet.name, cell.ref)];
          return edit ? edit.text : (cell.text ?? '');
        };
        const cellValue = (row, column) => {
          const cell = sheet.rows[row] ? sheet.rows[row][column] : null;
          if (!cell) return null;
          const edit = edits[cellKey(sheet.name, cell.ref)];
          const text = edit ? edit.text : (cell.text ?? '');
          if (text === '') return null;
          if (cell.type === 'number' || cell.type === 'date') {
            const number = Number(text);
            return cell.type === 'number' && Number.isFinite(number) ? number : text;
          }
          if (cell.type === 'boolean') return /^(true|1)$/iu.test(text);
          if (cell.type === 'formula') {
            const number = Number(text);
            return Number.isFinite(number) ? number : text;
          }
          return text;
        };
        const blocks = [];
        let totalRows = 0;
        for (const [index, currentRange] of ranges.entries()) {
          const bounds = rangeBoundsOf(currentRange, sheet);
          if (!bounds) continue;
          const headerRow = headerAt(index);
          const used = new Set();
          const columns = [];
          for (let column = bounds.left; column <= bounds.right; column += 1) {
            let name = headerRow ? cellText(bounds.top, column).trim() : '';
            if (name === '') name = `列${column - bounds.left + 1}`;
            name = name.slice(0, 200);
            let unique = name;
            let suffix = 2;
            while (used.has(unique)) {
              unique = `${name}_${suffix}`;
              suffix += 1;
            }
            used.add(unique);
            columns.push(unique);
          }
          const rows = [];
          const first = bounds.top + (headerRow ? 1 : 0);
          for (let row = first; row <= bounds.bottom; row += 1) {
            const values = [];
            for (let column = bounds.left; column <= bounds.right; column += 1) values.push(cellValue(row, column));
            rows.push(values);
          }
          totalRows += rows.length;
          blocks.push({
            columns,
            rows,
            rangeLabel: rangeLabelOf(bounds),
            a1: `${columnName(bounds.left)}${bounds.top + 1}:${columnName(bounds.right)}${bounds.bottom + 1}`,
          });
        }
        return blocks.length === 0 ? null : { blocks, totalRows };
      }, [edits, extraRanges, range, rangeBoundsOf, rangeLabelOf, sheet]);

      const openSendPanel = useCallback(async () => {
        const ranges = range ? [range, ...extraRanges] : extraRanges;
        if (!sheet || ranges.length === 0) {
          setNotice(translate('send.noSelection'));
          return;
        }
        const current = targetRef.current;
        const fileName = current ? current.path.split(/[\\/]/u).pop() : 'selection';
        setSendPanel({
          loading: true,
          sending: false,
          error: null,
          headers: ranges.map(item => {
            const bounds = rangeBoundsOf(item, sheet);
            return bounds ? bounds.rows > 1 : false;
          }),
          mode: 'separate',
          name: `${fileName} · ${sheet.name} · ${selectionLabel()}`.slice(0, 120),
        });
        try {
          const response = await fetch('/api/data-console/settings', { credentials: 'same-origin' });
          if (!response.ok) return;
          const body = await response.json();
          const mode = body?.settings?.multiSelectionMode === 'append' ? 'append' : 'separate';
          setSendPanel(currentPanel => (currentPanel === null ? currentPanel : { ...currentPanel, mode, loading: false }));
        } catch {
          // Data Console absent: keep the safe default and let Send report it.
        } finally {
          setSendPanel(currentPanel => (currentPanel === null ? currentPanel : { ...currentPanel, loading: false }));
        }
      }, [extraRanges, range, rangeBoundsOf, selectionLabel, sheet]);

      const sendSelection = useCallback(async () => {
        if (!sendPanel || sendPanel.loading || sendPanel.sending || !sheet) return;
        const data = buildSelection(sendPanel.headers);
        if (data === null) return;
        if (data.totalRows === 0) {
          setSendPanel(currentPanel => (currentPanel === null ? currentPanel : {
            ...currentPanel, error: { code: 'no-rows', message: translate('send.noRows') },
          }));
          return;
        }
        const current = targetRef.current;
        setSendPanel(currentPanel => (currentPanel === null ? currentPanel : { ...currentPanel, sending: true, error: null }));
        try {
          const response = await fetch('/api/data-console/selection', {
            method: 'POST',
            credentials: 'same-origin',
            headers: { 'content-type': 'application/json' },
            body: JSON.stringify({
              sessionId: current ? current.sessionId : null,
              name: sendPanel.name,
              mode: sendPanel.mode,
              blocks: data.blocks.map((block, index) => ({
                columns: block.columns,
                rows: block.rows,
                source: {
                  path: absolutePath || (current ? current.path : ''),
                  sheet: sheet.name,
                  range: block.rangeLabel,
                  a1: block.a1,
                  header: sendPanel.headers[index] === true,
                  modified: dirtyCount > 0,
                },
              })),
            }),
          });
          let body = null;
          try { body = await response.json(); } catch { body = null; }
          if (!response.ok || !body || body.ok === false) {
            const code = body?.error?.code ?? (response.status === 404 ? 'data-console-missing' : 'selection-failed');
            throw Object.assign(new Error(body?.error?.message ?? `HTTP ${response.status}`), { code });
          }
          const datasets = Array.isArray(body.datasets) ? body.datasets : (body.dataset ? [body.dataset] : []);
          window.dispatchEvent(new CustomEvent(DATA_CONSOLE_EVENT, {
            detail: {
              sessionId: current ? current.sessionId : null,
              datasetId: datasets[0]?.id ?? null,
              datasetIds: datasets.map(dataset => dataset.id),
              path: datasets[0]?.path,
            },
          }));
          setNotice(translate('status.selectionSent'));
          setSendPanel(null);
        } catch (failure) {
          setSendPanel(currentPanel => (currentPanel === null ? currentPanel : { ...currentPanel, sending: false, error: failure }));
        }
      }, [absolutePath, buildSelection, dirtyCount, sendPanel, sheet]);

      const validateValue = useCallback((cell, value) => {
        const kind = kindOf(cell);
        const trimmed = value.trim();
        if (kind === 'number' && trimmed !== '') {
          const number = Number(trimmed);
          if (!Number.isFinite(number)) return { code: 'invalid-number', message: translate('error.invalid-number') };
        }
        if (kind === 'date' && trimmed !== ''
          && !/^\d{4}-\d{2}-\d{2}([ T]\d{2}:\d{2}(:\d{2})?)?$/u.test(trimmed)) {
          return { code: 'invalid-date', message: translate('error.invalid-date') };
        }
        if (kind === 'boolean' && !/^(true|false|1|0)$/iu.test(trimmed)) {
          return { code: 'invalid-boolean', message: translate('error.invalid-boolean') };
        }
        if (kind === 'error' && !/^#[A-Z0-9_/!?]+$/iu.test(trimmed)) {
          return { code: 'invalid-error', message: translate('error.invalid-error') };
        }
        if (kind === 'formula' && trimmed.replace(/^=/u, '').trim() === '') {
          return { code: 'invalid-formula', message: translate('error.invalid-formula') };
        }
        return null;
      }, [kindOf]);

      const commitEdit = useCallback((cell, value) => {
        if (!cell || !sheet) return;
        const editKey = cellKey(sheet.name, cell.ref);
        const next = { ...editsRef.current };
        if (value === inputValueOf(cell)) delete next[editKey];
        else next[editKey] = { sheet: sheet.name, ref: cell.ref, text: value, kind: kindOf(cell) };
        editsRef.current = next;
        setEdits(next);
      }, [inputValueOf, kindOf, sheet]);

      const beginEdit = useCallback((row, column) => {
        if (!sheet) return;
        const cell = sheet.rows[row] ? sheet.rows[row][column] : null;
        if (!cell) return;
        if (!canEdit(cell)) {
          setNotice(reasonText(cell.reason) || translate('reason.empty-cell'));
          return;
        }
        const editKey = cellKey(sheet.name, cell.ref);
        const edit = edits[editKey];
        setSelected({ row, column, ref: cell.ref });
        setEditing({ row, column, ref: cell.ref, value: edit ? edit.text : inputValueOf(cell) });
        setFormulaValue(edit ? edit.text : inputValueOf(cell));
      }, [canEdit, edits, inputValueOf, sheet]);

      const finishEdit = useCallback((commit) => {
        const active = editing;
        if (!active || !sheet) return;
        const cell = sheet.rows[active.row] ? sheet.rows[active.row][active.column] : null;
        if (!commit) {
          setEditing(null);
          if (cell) setFormulaValue(inputValueOf(cell));
          return;
        }
        if (cell) {
          const failure = validateValue(cell, active.value);
          if (failure !== null) {
            setError(failure);
            return;
          }
        }
        setEditing(null);
        if (!cell) return;
        commitEdit(cell, active.value);
        setFormulaValue(active.value);
      }, [commitEdit, editing, inputValueOf, sheet, validateValue]);

      const save = useCallback(async () => {
        if (!workbook || dirtyCount === 0) return;
        const current = targetRef.current;
        if (!current) return;
        const pending = Object.values(editsRef.current).filter(edit => edit && edit.sheet && edit.ref);
        if (pending.length === 0) return;
        const saveMode = pending.some(edit => UNRESTRICTED_KINDS.has(edit.kind)) ? 'unrestricted' : 'restricted';
        setBusy(true);
        setError(null);
        setNotice(null);
        try {
          const result = await callApi('save', {
            sessionId: current.sessionId,
            path: current.path,
            expectedVersion: version,
            mode: saveMode,
            edits: pending.map(edit => ({ sheet: edit.sheet, ref: edit.ref, text: edit.text, kind: edit.kind })),
          });
          setVersion(result.version);
          const changed = Array.isArray(result.changed) ? result.changed : [];
          setWorkbook(previous => {
            if (previous === null) return previous;
            const bySheet = new Map();
            for (const item of changed) {
              if (!bySheet.has(item.sheet)) bySheet.set(item.sheet, new Map());
              bySheet.get(item.sheet).set(item.ref, item);
            }
            return {
              ...previous,
              sheets: previous.sheets.map(item => {
                const updates = bySheet.get(item.name);
                if (!updates) return item;
                return {
                  ...item,
                  rows: item.rows.map(line => line.map(cell => {
                    if (!cell || !updates.has(cell.ref)) return cell;
                    const update = updates.get(cell.ref);
                    const after = update.afterDisplay ?? update.after;
                    return { ...cell, text: after, raw: update.after, editText: update.after };
                  })),
                };
              }),
            };
          });
          const sent = new Map(pending.map(edit => [cellKey(edit.sheet, edit.ref), edit.text]));
          setEdits(previous => {
            const next = { ...previous };
            for (const edit of pending) {
              const editKey = cellKey(edit.sheet, edit.ref);
              if (next[editKey] && next[editKey].text === sent.get(editKey)) delete next[editKey];
            }
            return next;
          });
          setLastDiff(changed);
          setNotice(translate('status.saved', { count: changed.length }));
        } catch (failure) {
          setError(failure);
        } finally {
          setBusy(false);
        }
      }, [dirtyCount, version, workbook]);

      useEffect(() => {
        const onKeyDown = event => {
          if (!(event.ctrlKey || event.metaKey) || event.key.toLowerCase() !== 's') return;
          event.preventDefault();
          if (!busy) void save();
        };
        window.addEventListener('keydown', onKeyDown);
        return () => window.removeEventListener('keydown', onKeyDown);
      }, [busy, save]);

      const submitSaveAs = useCallback(async (targetPath, confirmed) => {
        const current = targetRef.current;
        if (!current || !workbook) return;
        const pending = Object.values(editsRef.current).filter(edit => edit && edit.sheet && edit.ref);
        const saveMode = pending.some(edit => UNRESTRICTED_KINDS.has(edit.kind)) ? 'unrestricted' : 'restricted';
        setBusy(true);
        setError(null);
        setNotice(null);
        try {
          const result = await callApi('save-as', {
            sessionId: current.sessionId,
            path: current.path,
            expectedVersion: version,
            targetPath,
            overwrite: confirmed === true,
            mode: saveMode,
            edits: pending.map(edit => ({ sheet: edit.sheet, ref: edit.ref, text: edit.text, kind: edit.kind })),
          });
          const sent = new Map(pending.map(edit => [cellKey(edit.sheet, edit.ref), edit.text]));
          setEdits(previous => {
            const next = { ...previous };
            for (const edit of pending) {
              const editKey = cellKey(edit.sheet, edit.ref);
              if (next[editKey] && next[editKey].text === sent.get(editKey)) delete next[editKey];
            }
            return next;
          });
          setLastDiff(Array.isArray(result.changed) ? result.changed : []);
          setNotice(translate('status.savedAs', { path: result.target ?? targetPath }));
          setSaveAs(null);
        } catch (failure) {
          setError(failure);
          setSaveAs(currentState => (currentState === null ? currentState : { ...currentState, error: failure }));
        } finally {
          setBusy(false);
        }
      }, [version, workbook]);

      const chooseSaveAs = useCallback(async () => {
        const current = targetRef.current;
        if (!current) return;
        setBusy(true);
        setError(null);
        setNotice(null);
        try {
          const picked = await callApi('pick-save-path', {
            sessionId: current.sessionId,
            path: current.path,
            suggestedName: copySuggestionName(current.path),
            title: translate('saveAs.title'),
          });
          if (picked.canceled) return;
          await submitSaveAs(picked.targetPath, true);
        } catch (failure) {
          if (failure.code === 'dialog-unavailable' || failure.code === 'dialog-timeout') {
            setSaveAs({ path: copySuggestionPath(current.path), confirmed: false, error: null });
            setNotice(translate('error.dialog-unavailable'));
          } else {
            setError(failure);
          }
        } finally {
          setBusy(false);
        }
      }, [submitSaveAs]);

      const openInDataConsole = useCallback(async () => {
        const current = targetRef.current;
        if (!current || absolutePath === '') return;
        if (dirtyCount > 0) {
          setNotice(translate('status.saveFirst'));
          return;
        }
        setBusy(true);
        setError(null);
        setNotice(null);
        try {
          const response = await fetch(DATA_CONSOLE_OPEN, {
            method: 'POST',
            headers: { 'content-type': 'application/json' },
            credentials: 'same-origin',
            body: JSON.stringify({
              path: absolutePath,
              baseDir: absolutePath.slice(0, Math.max(absolutePath.lastIndexOf('/'), absolutePath.lastIndexOf('\\')) + 1),
              sessionId: current.sessionId,
            }),
          });
          let data = null;
          try {
            data = await response.json();
          } catch {
            data = null;
          }
          if (response.status === 404 || (data && data.ok === false && /unknown|not found/i.test(data.error?.message || ''))) {
            throw Object.assign(new Error(translate('error.data-console-missing')), { code: 'data-console-missing' });
          }
          if (!response.ok || !data || data.ok !== true) {
            throw Object.assign(new Error((data && data.error && data.error.message) || translate('error.http', { status: response.status })), {
              code: (data && data.error && data.error.code) || `http-${response.status}`,
            });
          }
          window.dispatchEvent(new CustomEvent(DATA_CONSOLE_EVENT, {
            detail: { sessionId: current.sessionId, datasetId: data.dataset?.id ?? null, path: absolutePath },
          }));
          const hasFormula = Boolean(workbook && workbook.stats && workbook.stats.hasFormula);
          setNotice(hasFormula ? `${translate('status.dataConsoleOpened')} ${translate('status.formulaWarning')}` : translate('status.dataConsoleOpened'));
        } catch (failure) {
          setError(failure);
        } finally {
          setBusy(false);
        }
      }, [absolutePath, dirtyCount, workbook]);

      const gridKeyDown = useCallback(event => {
        if (editing || !sheet || !selected) return;
        if (event.target && event.target.tagName === 'INPUT') return;
        if (event.key === 'Enter') {
          event.preventDefault();
          beginEdit(selected.row, selected.column);
          return;
        }
        if (event.key === 'Escape') {
          setSelected(null);
          setRange(null);
          setExtraRanges([]);
          return;
        }
        const rowDelta = event.key === 'ArrowDown' ? 1 : event.key === 'ArrowUp' ? -1 : 0;
        const colDelta = event.key === 'ArrowRight' ? 1 : event.key === 'ArrowLeft' ? -1 : 0;
        if (rowDelta === 0 && colDelta === 0) return;
        event.preventDefault();
        const row = Math.max(0, Math.min(sheet.rowCount - 1, selected.row + rowDelta));
        const column = Math.max(0, Math.min(sheet.colCount - 1, selected.column + colDelta));
        if (sheet.rows[row] && sheet.rows[row][column]) {
          if (event.shiftKey) extendRange(row, column);
          else selectCell(row, column);
        }
      }, [beginEdit, editing, extendRange, selectCell, selected, sheet]);

      const diffNodes = (lastDiff || []).map(item => h('div', { key: `${item.sheet}:${item.ref}`, style: styles.diffRow },
        h('div', { style: styles.diffLabel }, `${item.sheet} · ${item.ref}`),
        h('div', { style: styles.diffBefore }, item.before === '' ? translate('empty.text') : item.before),
        h('div', { style: styles.diffAfter }, item.after === '' ? translate('empty.text') : item.after)));

      const columnHeaders = [];
      const gridRows = [];
      const currentRanges = range ? [range, ...extraRanges] : extraRanges;
      const rangeBoundsList = currentRanges.map(item => rangeBoundsOf(item, sheet)).filter(Boolean);
      const inAnyRange = (row, column) => rangeBoundsList.some(bounds => (
        row >= bounds.top && row <= bounds.bottom && column >= bounds.left && column <= bounds.right
      ));
      if (sheet) {
        columnHeaders.push(h('th', {
          key: 'corner',
          style: styles.corner,
          title: translate('selection.all'),
          onMouseDown: event => { event.preventDefault(); selectAll(); },
        }, ''));
        for (let column = 0; column < sheet.colCount; column += 1) {
          const active = rangeBoundsList.some(bounds => column >= bounds.left && column <= bounds.right);
          columnHeaders.push(h('th', {
            key: `c${column}`,
            style: active ? { ...styles.column, ...styles.headerSelected, width: sheet.widths[column] ? Math.min(260, Math.max(64, sheet.widths[column] * 7 + 20)) : 110 } : { ...styles.column, width: sheet.widths[column] ? Math.min(260, Math.max(64, sheet.widths[column] * 7 + 20)) : 110 },
            onMouseDown: event => { event.preventDefault(); selectColumn(column, event.shiftKey, event.ctrlKey || event.metaKey); },
          }, columnName(column)));
        }
        const mergeMap = new Map();
        for (const merge of sheet.merges || []) mergeMap.set(`${merge.top}:${merge.left}`, merge);
        const covered = new Set();
        for (const merge of sheet.merges || []) {
          for (let row = merge.top; row <= merge.bottom; row += 1) {
            for (let column = merge.left; column <= merge.right; column += 1) {
              if (row !== merge.top || column !== merge.left) covered.add(`${row}:${column}`);
            }
          }
        }
        for (let row = 0; row < sheet.rowCount; row += 1) {
          const rowActive = rangeBoundsList.some(bounds => row >= bounds.top && row <= bounds.bottom);
          const cells = [h('th', {
            key: `r${row}`,
            style: rowActive ? { ...styles.rowNumber, ...styles.headerSelected } : styles.rowNumber,
            onMouseDown: event => { event.preventDefault(); selectRow(row, event.shiftKey, event.ctrlKey || event.metaKey); },
          }, String(row + 1))];
          for (let column = 0; column < sheet.colCount; column += 1) {
            if (covered.has(`${row}:${column}`)) continue;
            const cell = sheet.rows[row] ? sheet.rows[row][column] : null;
            const merge = mergeMap.get(`${row}:${column}`);
            const colSpan = merge ? merge.right - merge.left + 1 : 1;
            const selectedHere = selected && selected.row === row && selected.column === column;
            const editingHere = editing && editing.row === row && editing.column === column;
            const edit = cell ? edits[cellKey(sheet.name, cell.ref)] : null;
            const display = edit ? edit.text : (cell ? cell.text : '');
            const cellStyle = { ...styles.cell };
            if (cell && !canEdit(cell)) Object.assign(cellStyle, styles.cellLocked);
            if (cell && cell.style) {
              if (cell.style.fill) cellStyle.background = cell.style.fill;
              if (cell.style.bold) cellStyle.fontWeight = 600;
              if (cell.style.italic) cellStyle.fontStyle = 'italic';
              if (cell.style.color) cellStyle.color = cell.style.color;
              if (cell.style.align) cellStyle.textAlign = cell.style.align;
            }
            if (edit) cellStyle.background = 'rgba(201,138,0,0.18)';
            if (inAnyRange(row, column)) Object.assign(cellStyle, styles.cellInRange);
            if (selectedHere) Object.assign(cellStyle, styles.cellSelected);
            const title = cell && !canEdit(cell) ? reasonText(cell.reason) : '';
            cells.push(h('td', {
              key: `c${row}-${column}`,
              colSpan,
              style: cellStyle,
              title,
              onMouseDown: event => {
                if (event.target && event.target.tagName === 'INPUT') return;
                event.preventDefault();
                beginRange(row, column, event.shiftKey, event.ctrlKey || event.metaKey);
              },
              onMouseEnter: () => { if (dragging) extendRange(row, column); },
              onDoubleClick: () => { if (cell) beginEdit(row, column); },
              children: editingHere
                ? h('input', {
                  style: styles.cellInput,
                  autoFocus: true,
                  value: editing.value,
                  onChange: event => setEditing(current => (current === null ? current : { ...current, value: event.target.value })),
                  onBlur: () => finishEdit(true),
                  onKeyDown: event => {
                    if (event.key === 'Enter') { event.preventDefault(); finishEdit(true); }
                    if (event.key === 'Escape') { event.preventDefault(); finishEdit(false); }
                  },
                })
                : (display === '' ? '' : display),
            }));
          }
          gridRows.push(h('tr', { key: `row${row}` }, cells));
        }
      }

      const currentCell = selected && sheet && sheet.rows[selected.row] ? sheet.rows[selected.row][selected.column] : null;
      const formulaDisabled = !currentCell || !canEdit(currentCell);

      return h('div', { style: styles.root, onKeyDown: gridKeyDown },
        h('div', { style: styles.toolbar },
          h('div', { style: styles.meta },
            h('div', { style: styles.path, title: target ? target.path : '' }, target ? target.path : translate('error.address')),
            h('div', { style: styles.state },
              outside ? `${translate('status.outsideWorkspace')} · ` : '',
              busy ? translate('status.reading') : (dirtyCount > 0 ? translate('status.unsaved', { count: dirtyCount }) : translate('status.noChanges')),
              range ? ` · ${selectionLabel()}` : '')),
          h('div', { style: styles.actions },
            h('div', { style: styles.segmented },
              h('button', {
                type: 'button',
                style: mode === 'restricted' ? styles.segmentActive : styles.segment,
                onClick: () => { setMode('restricted'); setEditing(null); },
              }, translate('mode.restricted')),
              h('button', {
                type: 'button',
                style: mode === 'unrestricted' ? styles.segmentActive : styles.segment,
                onClick: () => { setMode('unrestricted'); setEditing(null); },
              }, translate('mode.unrestricted'))),
            h('button', { type: 'button', style: styles.button, disabled: busy, onClick: () => { void load(); } }, translate('action.refresh')),
            h('button', { type: 'button', style: styles.button, disabled: busy, onClick: () => { void chooseSaveAs(); } }, translate('action.saveAs')),
            h('button', { type: 'button', style: styles.button, disabled: busy || currentRanges.length === 0, onClick: () => { void openSendPanel(); } }, translate('action.sendSelection')),
            h('button', { type: 'button', style: styles.button, disabled: busy, onClick: () => { void openInDataConsole(); } }, translate('action.openDataConsole')),
            h('button', { type: 'button', style: styles.primary, disabled: busy || dirtyCount === 0, onClick: () => { void save(); } }, translate('action.save')))),
        error ? h('div', { style: styles.error }, localizedError(error)) : null,
        notice ? h('div', { style: styles.notice }, notice) : null,
        sendPanel ? h('div', { style: styles.sendPanel },
          h('div', { style: styles.sendTitle }, translate('send.title')),
          h('div', { style: styles.sendHint }, selectionLabel()),
          h('div', { style: styles.sendHint }, translate('send.header')),
          currentRanges.map((item, index) => {
            const bounds = rangeBoundsOf(item, sheet);
            return h('label', { key: `header-${index}`, style: styles.sendRow },
              h('input', {
                type: 'checkbox',
                checked: sendPanel.headers[index] === true,
                disabled: sendPanel.loading || sendPanel.sending,
                onChange: event => setSendPanel(currentPanel => {
                  if (currentPanel === null) return currentPanel;
                  const headers = [...(currentPanel.headers ?? [])];
                  headers[index] = event.target.checked;
                  return { ...currentPanel, headers };
                }),
              }),
              `${rangeLabelOf(bounds)} · ${translate('send.header')}`);
          }),
          h('label', { style: styles.sendRow }, translate('send.mode'),
            h('select', {
              style: styles.saveAsInput,
              value: sendPanel.mode,
              disabled: sendPanel.loading || sendPanel.sending,
              onChange: event => setSendPanel(currentPanel => (currentPanel === null ? currentPanel : { ...currentPanel, mode: event.target.value })),
            },
            h('option', { value: 'separate' }, translate('send.modeSeparate')),
            h('option', { value: 'append' }, translate('send.modeAppend')))),
          h('label', { style: styles.sendRow }, translate('send.name'),
            h('input', {
              type: 'text',
              style: styles.saveAsInput,
              value: sendPanel.name,
              disabled: sendPanel.loading || sendPanel.sending,
              onChange: event => setSendPanel(currentPanel => (currentPanel === null ? currentPanel : { ...currentPanel, name: event.target.value })),
            })),
          sendPanel.error ? h('div', { style: styles.saveAsError }, localizedError(sendPanel.error)) : null,
          h('div', { style: styles.actions },
            h('button', { type: 'button', style: styles.button, disabled: sendPanel.sending, onClick: () => setSendPanel(null) }, translate('action.cancel')),
            h('button', { type: 'button', style: styles.primary, disabled: sendPanel.loading || sendPanel.sending, onClick: () => { void sendSelection(); } }, translate('send.send')))) : null,
        currentRanges.length > 0 ? h('div', { style: styles.chips },
          currentRanges.map((item, index) => {
            const bounds = rangeBoundsOf(item, sheet);
            if (!bounds) return null;
            return h('button', {
              key: `range-${index}`,
              type: 'button',
              style: index === 0 ? styles.chipActive : styles.chip,
              title: translate('selection.activate'),
              onClick: () => activateRange(index),
            },
            h('span', { style: { overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' } }, rangeLabelOf(bounds)),
            h('span', {
              role: 'button',
              title: translate('selection.remove'),
              style: styles.chipRemove,
              onClick: event => { event.stopPropagation(); removeRange(index); },
            }, '×'));
          }),
          h('button', { type: 'button', style: styles.button, onClick: clearRanges }, translate('selection.clear'))) : null,
        saveAs ? h('div', { style: styles.saveAs },
          h('div', { style: styles.saveAsHint }, translate('saveAs.hint')),
          h('div', { style: styles.saveAsRow },
            h('input', {
              type: 'text',
              style: styles.saveAsInput,
              value: saveAs.path,
              spellCheck: false,
              onChange: event => setSaveAs(current => (current === null ? current : { ...current, path: event.target.value })),
              onKeyDown: event => {
                if (event.key === 'Enter') {
                  event.preventDefault();
                  void submitSaveAs(saveAs.path, false);
                }
                if (event.key === 'Escape') setSaveAs(null);
              },
            }),
            h('div', { style: styles.actions },
              h('button', { type: 'button', style: styles.button, onClick: () => setSaveAs(null) }, translate('action.cancel')),
              h('button', {
                type: 'button',
                style: styles.primary,
                disabled: busy || saveAs.path.trim() === '',
                onClick: () => { void submitSaveAs(saveAs.path, false); },
              }, translate('action.saveAs')))),
          saveAs.error ? h('div', { style: styles.saveAsError }, localizedError(saveAs.error)) : null) : null,
        workbook && workbook.stats && workbook.stats.hasFormula
          ? h('div', { style: styles.formulaBanner }, translate('formula.banner'))
          : null,
        mode === 'unrestricted'
          ? h('div', { style: styles.modeBanner }, translate('status.modeUnrestrictedHint'))
          : null,
        workbook ? h('div', { style: styles.tabs },
          workbook.sheets.map((item, index) => h('button', {
            key: item.name,
            type: 'button',
            style: index === sheetIndex ? styles.tabActive : styles.tab,
            onClick: () => {
              setSheetIndex(index);
              setSelected(null);
              setRange(null);
              setExtraRanges([]);
              setEditing(null);
              setSendPanel(null);
              setFormulaValue('');
            },
          }, item.name))) : null,
        workbook ? h('div', { style: styles.formula },
          h('div', { style: styles.formulaRef }, selected ? selected.ref : ''),
          h('input', {
            style: styles.formulaInput,
            value: formulaValue,
            disabled: formulaDisabled,
            placeholder: currentCell && !canEdit(currentCell) ? reasonText(currentCell.reason) : '',
            onChange: event => setFormulaValue(event.target.value),
            onKeyDown: event => {
              if (event.key !== 'Enter' || !currentCell) return;
              event.preventDefault();
              const failure = validateValue(currentCell, formulaValue);
              if (failure !== null) {
                setError(failure);
                return;
              }
              commitEdit(currentCell, formulaValue);
            },
          })) : null,
        busy && !workbook ? h('div', { style: styles.loading }, translate('status.reading')) : null,
        sheet ? h('div', { style: styles.grid },
          h('table', { style: styles.table },
            h('thead', null, h('tr', null, columnHeaders)),
            h('tbody', null, gridRows))) : null,
        lastDiff && lastDiff.length > 0 ? h('div', { style: styles.diff },
          h('div', { style: styles.diffTitle }, translate('diff.title')),
          diffNodes) : null,
        workbook ? h('div', { style: styles.footer },
          translate('footer.stats', {
            editable: workbook.sheets.reduce((total, item) => total + item.rows.reduce(
              (lineTotal, line) => lineTotal + line.reduce(
                (cellTotal, cell) => cellTotal + (cell && canEdit(cell) ? 1 : 0), 0), 0), 0),
            cells: workbook.stats?.cells ?? 0,
          })) : null);
    }

    return {
      inject: ['slots', 'documentPreviews', 'locale'],
      apply(ctx) {
        ctx.effect(() => ctx.locale.register(NS, { zh: ZH, en: EN }), 'excel-limited-editor: dictionaries');
        locale = {
          t: ctx.locale.bind(NS),
          subscribe: callback => ctx.locale.subscribe(callback),
          getSnapshot: () => ctx.locale.getSnapshot(),
        };
        ctx.effect(() => ctx.documentPreviews.register({
          id: RENDERER_ID,
          extensions: ['xlsx'],
          binaryExtensions: ['xlsx'],
          priority: 'extension',
          title: () => translate('renderer.title'),
          loading: 'renderer',
        }), 'excel-limited-editor: renderer');
        ctx.effect(() => ctx.slots.inject('sidebar.right.tab.document', () => ctx.slots.register({
          name: 'sidebar.right.tab.document',
          key: RENDERER_ID,
        }, EditorBody)), 'excel-limited-editor: body');
      },
    };
  },
});
