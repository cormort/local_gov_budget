// 自動貼表自我檢查：一個資料夾進、彙總表出；重複、讀不進來、沒有該工作表的檔案都要列在查對，原始檔不動
const assert = require('assert'), fs = require('fs'), os = require('os'), path = require('path');
const ExcelJS = require('exceljs');
const { autoPaste, pickFolder } = require('./auto-paste.js');
(async () => {
    const F = JSON.parse(fs.readFileSync(path.join(__dirname, 'surveys/orgs.json'))).sortOrder.filter(n => n.endsWith('基金')).slice(0, 5);
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'auto-paste-'));
    try {
        const put = async (name, at, own, vals, second = true) => {
            const wb = new ExcelJS.Workbook();
            for (const s of second ? ['甲表', '乙表'] : ['甲表']) {
                const ws = wb.addWorksheet(s);
                ws.addRow(['測試表']); ws.addRow(['基金名稱', '預算數', '決算數']);
                F.forEach(n => ws.addRow([n, ...(n === own ? vals.map(v => s === '乙表' ? v + 1 : v) : [])]));
            }
            await wb.xlsx.writeFile(path.join(dir, name)); fs.utimesSync(path.join(dir, name), at, at);
        };
        await put('空白範本.xlsx', 100, null, []);
        await put(`${F[0]}-更正.xlsx`, 300, F[0], [10, 9]); // 較新的要採用，不看檔名順序
        await put(`${F[0]}-舊.xlsx`, 200, F[0], [1, 1]);
        await put(`${F[1]}.xlsx`, 200, F[1], [20, 19], false);
        await put(`${F[2]}.xlsx`, 200, null, []);             // 寄回來但沒填
        await put('說不出是誰.xlsx', 200, F[3], [7, 6], false); // 檔名認不出機關，填了 F[3]
        fs.writeFileSync(path.join(dir, '壞檔.xlsx'), 'not excel');
        fs.writeFileSync(path.join(dir, '~$暫存.xlsx'), 'x');
        const before = fs.readdirSync(dir).map(n => [n, fs.readFileSync(path.join(dir, n), 'base64')]);
        const { outputs } = await autoPaste(dir, 'fill', names => { assert.deepStrictEqual(names, ['甲表', '乙表']); return names; });
        const read = async o => { const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(o.file); const ws = wb.worksheets[0];
            return { rows: [3, 4, 5, 6, 7].map(r => [2, 3].map(c => ws.getRow(r).getCell(c).value)), checks: wb.getWorksheet('查對').getColumn(1).values.filter(Boolean),
            status: wb.getWorksheet('繳交狀態').getSheetValues().slice(2).map(r => r.slice(1)) }; };
        const a = await read(outputs[0]), b = await read(outputs[1]);
        assert.deepStrictEqual(a.rows, [[10, 9], [20, 19], [null, null], [7, 6], [null, null]]);
        assert.deepStrictEqual(a.status, [
            [F[0], '✅ 已回傳', `${F[0]}-更正.xlsx`, 1], [F[1], '✅ 已回傳', `${F[1]}.xlsx`, 1], [F[2], '⚠️ 有檔案但沒有資料', `${F[2]}.xlsx`, 0],
            [F[3], '⚠️ 由別的檔案填入', '說不出是誰.xlsx', 1], [F[4], '❌ 未回傳', '', 0]]);
        assert.deepStrictEqual(b.rows, [[11, 10], ...Array(4).fill([null, null])], '沒有乙表的檔案不能拿甲表的數字來貼');
        ['檔案讀不進來', '同一機關有多份檔案'].forEach(k => assert.ok(a.checks.includes(k), k));
        assert.ok(b.checks.includes('工作表名稱不同'));
        assert.deepStrictEqual(b.status[1], [F[1], '⚠️ 有檔案但沒有這張工作表', `${F[1]}.xlsx`, 0]);
        before.forEach(([n, x]) => assert.strictEqual(fs.readFileSync(path.join(dir, n), 'base64'), x, `${n} 不能被改動`));
        // 再跑一次：上次的結果不會被當成回傳檔；沒有範本的接續貼上也能用
        fs.rmSync(path.join(dir, '空白範本.xlsx'));
        const again = await autoPaste(dir, 'stack');
        assert.strictEqual(again.outputs[0].used, 4);
        assert.deepStrictEqual((await read(again.outputs[0])).status.slice(0, 3).map(r => [r[0], r[1], r[3]]), [[F[0], '✅ 已回傳', 1], [F[1], '✅ 已回傳', 1], [F[2], '⚠️ 有檔案但沒有資料', 1]], '只有名稱的列照貼，但不算有填');
        // 選到沒有 Excel 的資料夾（只有子資料夾也算）：提示要寫出選到哪裡並重選；取消就結束
        const empty = path.join(dir, '空的'), prompts = [], picks = [empty, dir];
        fs.mkdirSync(path.join(empty, '子資料夾'), { recursive: true });
        assert.strictEqual(pickFolder((_, p) => { prompts.push(p); return picks.shift(); }), dir);
        assert.ok(prompts.length === 2 && prompts[1].includes(empty));
        assert.strictEqual(pickFolder((_, p) => p.includes(empty) ? null : empty), null);
        console.log('auto-paste: all checks passed');
    } finally { fs.rmSync(dir, { recursive: true, force: true }); }
})().catch(e => { console.error(e); process.exit(1); });
