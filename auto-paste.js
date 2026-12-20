// 自動貼表：選一個資料夾，把裡面的回傳檔貼成彙總表。規則全部沿用網頁版的 paste.js，這裡只負責選檔、存檔與提醒
// 雙擊「自動貼表.command」，或 node auto-paste.js 資料夾 fill|stack [工作表…]
const fs = require('fs'), path = require('path'), vm = require('vm'), { execFileSync } = require('child_process');
const OUT = '自動貼表結果_'; // 產出的檔名開頭；下次執行時略過，不會把結果又貼進去

function loadEngine() {
    if (globalThis.ps_auto) return globalThis.ps_auto;
    global.ExcelJS = require('exceljs');
    global.XLSX = require('xlsx');
    Object.assign(global, require('./form-builder.js'));
    global.document = { getElementById: () => ({ classList: { toggle() {} } }), addEventListener() {} };
    vm.runInThisContext(fs.readFileSync(path.join(__dirname, 'paste.js'), 'utf8') + `;globalThis.ps_auto = {
        init: (orgs, mode) => { ps_orgs = orgs; ps_files = []; ps_base = null; ps_mode = mode; },
        files: f => f ? (ps_files = f) : ps_files, base: () => ps_base, setBase: ps_setBase, add: ps_addFiles,
        plan: ps_fillPlan, stackChecks: () => ps_stackChecks(), build: () => ps_build() };`);
    return globalThis.ps_auto;
}

// 繳交狀態：[基金, 狀態, 來源檔案, 貼上列數]
// 依項目填入：範本上的每個基金都列，沒回傳的看得出來；接續貼上沒有應繳名單，只列收到的檔案
function statusRows(T, all, plan) {
    const rows = [], inUse = new Set(T.files()), join = fs => fs.map(f => f.file).join('、');
    const empty = fs => fs.some(f => inUse.has(f)) ? '⚠️ 有檔案但沒有資料' : '⚠️ 有檔案但沒有這張工作表';
    const files = all.filter(f => !f.tpl);
    if (plan) {
        const fills = new Set(plan.fills.map(x => x.r));
        plan.items.filter(it => it.std).forEach(it => {
            // 基金自己那列，加上底下算它的明細列
            const own = plan.items.filter(x => x === it || (!x.std && x.sec === it.std)), got = own.filter(x => fills.has(x.r));
            const used = got.flatMap(x => x.cands.filter(c => c.used)), from = [...new Set(used.map(c => c.f))], sent = files.filter(f => f.owners.includes(it.std));
            const clash = own.filter(x => x.cands.length && !fills.has(x.r)).flatMap(x => x.cands.map(c => c.f));
            rows.push(clash.length ? [it.a, '⚠️ 多份檔案不同，沒有填入', join([...new Set(clash)]), got.length]
                : got.length ? [it.a, used.some(c => c.owner) ? '✅ 已回傳' : '⚠️ 由別的檔案填入', join(from), got.length]
                : sent.length ? [it.a, empty(sent), join(sent), 0] : [it.a, '❌ 未回傳', '', 0]);
        });
        return rows;
    }
    // 只有名稱、其他欄空白（或公式算出來是 0、錯誤值）的列不算有填
    const hasData = (f, row) => { const cols = Object.values(f.cmap.map).filter(c => c !== f.cmap.key);
        return !cols.length || cols.some(c => { const v = f.ws.getRow(row).getCell(c).value;
            return v && typeof v === 'object' && ('formula' in v || 'sharedFormula' in v) ? typeof v.result === 'number' && v.result !== 0 : v != null && String(v.richText ? v.richText.map(t => t.text).join('') : v).trim() !== ''; }); };
    files.forEach(f => {
        const pasted = inUse.has(f) ? f.rows : [], split = f.owners.length > 1 && f.fundOf?.size;
        (split ? f.owners : [f.owners.join('、') || '（檔名認不出機關）']).forEach(o => {
            const mine = split ? pasted.filter(r => f.fundOf.get(r) === o) : pasted;
            rows.push([o, mine.some(r => hasData(f, r)) ? '✅ 已回傳' : empty([f]), f.file, mine.length]);
        });
    });
    return rows;
}
function addStatusSheet(wb, rows) {
    const ws = wb.addWorksheet('繳交狀態', { views: [{ state: 'frozen', ySplit: 1 }] });
    ws.addRow(['基金', '狀態', '來源檔案', '貼上列數']).font = { bold: true };
    rows.forEach(r => ws.addRow(r));
    [40, 30, 70, 12].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
    ws.autoFilter = 'A1:D1';
}

const excelFiles = dir => fs.readdirSync(dir, { withFileTypes: true })
    .filter(d => d.isFile() && /\.(xlsx|xls|ods)$/i.test(d.name) && !/^(~\$|\.)/.test(d.name) && !d.name.startsWith(OUT));

// → { outputs: [{ file, sheet, used, rows, checks, status }], warnings }；pickSheets(可見工作表名稱) 回傳要彙整的工作表
async function autoPaste(dir, mode, pickSheets = names => names.slice(0, 1)) {
    const T = loadEngine(), warnings = [];
    T.init(JSON.parse(fs.readFileSync(path.join(__dirname, 'surveys/orgs.json'), 'utf8')), mode);
    globalThis.ps_render = notes => notes.forEach(n => warnings.push(['檔案讀不進來', '', '', n]));
    // 同一機關有兩份時 paste.js 採用後讀的那份，所以依修改時間由舊到新讀
    const list = excelFiles(dir)
        .map(d => ({ name: d.name, at: fs.statSync(path.join(dir, d.name)).mtimeMs }))
        .sort((a, b) => a.at - b.at || a.name.localeCompare(b.name));
    if (!list.length) throw new Error(`這個資料夾裡沒有 Excel 或 ODS 檔：${dir}`);
    await T.add(list.map(({ name }) => ({ name, arrayBuffer: async () => { const b = fs.readFileSync(path.join(dir, name)); return b.buffer.slice(b.byteOffset, b.byteOffset + b.length); } })));
    const all = [...T.files()], base = { ...T.base() };
    if (!all.some(f => !f.tpl)) throw new Error(['沒有可以貼的回傳檔', ...warnings.map(w => w[3])].join('\n'));
    list.filter(({ name }) => !all.some(f => f.file === name) && !warnings.some(w => w[3].startsWith(name + '：')))
        .forEach(({ name }) => warnings.push(['同一機關有多份檔案', '', name, '沒有採用，用的是修改時間較新的那份']));

    const names = T.base().ws.workbook.worksheets.filter(w => w.state === 'visible').map(w => w.name);
    const sheets = await pickSheets(names.length ? names : [base.sheet]);
    const d = new Date(), z = n => String(n).padStart(2, '0');
    const stamp = `${d.getFullYear()}${z(d.getMonth() + 1)}${z(d.getDate())}-${z(d.getHours())}${z(d.getMinutes())}${z(d.getSeconds())}`;
    const writeSheet = (T.writeSheet ??= globalThis.ps_checkSheet), outputs = []; // 留著原本的，重跑時不會一層包一層
    for (const [i, sheet] of sheets.entries()) {
        T.files(all);
        await T.setBase(base.name, base.buf, base.fromFile, sheet);
        const extra = [...warnings], other = all.filter(f => !f.tpl && f.ws.name !== sheet);
        // 預設那張找不到同名的，照網頁版改讀第一張；另外選的工作表就不讀，免得貼到別張表的資料
        other.forEach(f => extra.push(['工作表名稱不同', '', f.file, sheet === base.sheet ? `沒有「${sheet}」，改讀「${f.ws.name}」，請確認` : `沒有「${sheet}」，這份沒有讀入`]));
        if (sheet !== base.sheet) T.files(all.filter(f => !other.includes(f)));
        const data = T.files().filter(f => !f.tpl);
        if (!data.length) { outputs.push({ sheet, file: null, used: 0, rows: 0, checks: extra, status: [] }); continue; }
        const plan = mode === 'fill' ? T.plan() : null;
        const checks = [...extra, ...(plan ? plan.checks : T.stackChecks())];
        const status = statusRows(T, all, plan);
        globalThis.ps_checkSheet = wb => { addStatusSheet(wb, status); writeSheet(wb, checks); };
        const file = path.join(dir, `${OUT}${stamp}${sheets.length > 1 ? `_${i + 1}` : ''}.xlsx`);
        fs.writeFileSync(file, Buffer.from(await T.build()), { flag: 'wx' }); // wx：已經有同名檔就報錯，不覆蓋
        outputs.push({ sheet, file, used: data.length, rows: plan ? plan.fills.length : data.reduce((n, f) => n + f.rows.length, 0), checks, status });
    }
    return { outputs, warnings };
}

// macOS 對話框；文字一律用參數傳，檔名、工作表名稱裡的引號不會弄壞指令。按取消回傳 null
const SCRIPTS = {
    folder: 'on run argv\nactivate\nreturn POSIX path of (choose folder with prompt (item 1 of argv))\nend run',
    mode: 'on run argv\nactivate\nreturn button returned of (display dialog (item 1 of argv) buttons {"取消", "接續貼上", "依項目填入"} default button "依項目填入" cancel button "取消" with title "自動貼表")\nend run',
    sheets: 'on run argv\nactivate\nset r to choose from list argv with prompt "要彙整哪些工作表？（按住 ⌘ 可以選多個，各產生一份檔案）" default items {item 1 of argv} with multiple selections allowed\nif r is false then error number -128\nset AppleScript\'s text item delimiters to linefeed\nreturn r as text\nend run',
    done: 'on run argv\nactivate\ndisplay dialog (item 1 of argv) buttons {"好"} default button "好" with title "自動貼表"\nend run',
};
function ask(name, ...args) {
    try { return execFileSync('/usr/bin/osascript', ['-e', SCRIPTS[name], ...args], { encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] }).replace(/\n$/, ''); }
    catch (e) { if (/-128/.test(e.stderr || '')) return null; throw e; }
}

// 選到沒有 Excel 的資料夾就說明選到哪裡，直接重選；按取消回傳 null
function pickFolder(askFn = ask) {
    const prompt = '選擇放回傳檔的資料夾（空白範本也放在裡面，檔名要有「空白」或「範本」）';
    let dir = askFn('folder', prompt);
    while (dir && !excelFiles(dir).length) dir = askFn('folder', `「${dir}」裡沒有 Excel 或 ODS 檔（不會讀子資料夾），請重新選擇。`);
    return dir;
}

async function main([dir, mode, ...sheets]) {
    const gui = !dir;
    try {
        if (gui) {
            if (!(dir = pickFolder())) return;
            const m = ask('mode', '怎麼貼？\n\n依項目填入：每份都有全部基金，各機關只填自己那一列（例：決算執行情形）\n\n接續貼上：把各檔的列一份接一份貼在一起（例：協商彙總表）');
            if (!m) return;
            mode = m === '依項目填入' ? 'fill' : 'stack';
        }
        if (!['fill', 'stack'].includes(mode)) throw new Error('用法：node auto-paste.js 資料夾 fill|stack [工作表…]');
        console.log('讀取中，檔案多時要幾十秒…');
        const { outputs } = await autoPaste(dir, mode, names => {
            const bad = sheets.filter(s => !names.includes(s));
            if (bad.length) throw new Error(`找不到工作表：${bad.join('、')}`);
            if (!gui || names.length < 2) return sheets.length ? sheets : names.slice(0, 1);
            const r = ask('sheets', ...names);
            if (r === null) throw Object.assign(new Error('已取消'), { cancelled: true });
            return r.split('\n');
        });
        const text = outputs.map(o => o.file
            ? `「${o.sheet}」\n讀入 ${o.used} 份，貼上 ${o.rows} 列，查對 ${o.checks.length} 項\n繳交狀態：${['✅', '⚠️', '❌'].map(k => k + ' ' + o.status.filter(s => s[1].startsWith(k)).length).join('　')}${o.rows ? '' : `\n⚠️ 一列都沒貼到，可能要改選「${mode === 'fill' ? '接續貼上' : '依項目填入'}」`}\n→ ${path.basename(o.file)}`
            : `「${o.sheet}」\n沒有檔案有這張工作表，沒有產生`).join('\n\n');
        console.log('\n' + text);
        outputs.forEach(o => o.checks.forEach(c => console.log('  查對：' + c.filter(Boolean).join('｜'))));
        if (gui) {
            const first = outputs.find(o => o.file);
            if (first) execFileSync('/usr/bin/open', ['-R', first.file]);
            ask('done', text + '\n\n請打開檔案的「查對」工作表逐項確認。');
        }
    } catch (e) {
        if (e.cancelled) return;
        console.error('沒有完成：' + e.message);
        process.exitCode = 1;
        if (gui) try { ask('done', '沒有完成：' + e.message); } catch (_) { /* 終端機視窗已經有訊息 */ }
    }
}

if (require.main === module) main(process.argv.slice(2));
module.exports = { autoPaste, pickFolder, SCRIPTS };
