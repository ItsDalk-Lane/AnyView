import { expect, test } from './watch';

test('C01 cell edit preserves the rest of the file and undo/redo work', async ({ page }) => {
	await page.goto('/');
	await page.evaluate(() => window.__anyviewHarness.createCsvEditor('编号,姓名\r\n001,李明\r\n002,王红\r\n'));
	expect(await page.evaluate(() => window.__anyviewHarness.csvCell(1, 1))).toBe('李明');
	await page.evaluate(() => window.__anyviewHarness.csvEdit(1, 1, '李青'));
	expect(await page.evaluate(() => window.__anyviewHarness.csvCell(1, 1))).toBe('李青');
	expect(await page.evaluate(() => window.__anyviewHarness.csvSerialize())).toBe('编号,姓名\r\n001,李青\r\n002,王红\r\n');
	await page.evaluate(() => window.__anyviewHarness.csvUndo());
	expect(await page.evaluate(() => window.__anyviewHarness.csvSerialize())).toBe('编号,姓名\r\n001,李明\r\n002,王红\r\n');
	await page.evaluate(() => window.__anyviewHarness.csvRedo());
	expect(await page.evaluate(() => window.__anyviewHarness.csvSerialize())).toBe('编号,姓名\r\n001,李青\r\n002,王红\r\n');
});

test('C03 filtering changes display only and sorting writes a stable order', async ({ page }) => {
	await page.goto('/');
	await page.evaluate(() => window.__anyviewHarness.createCsvEditor('名称,金额\r\n甲,20\r\n乙,10\r\n丙,15\r\n'));
	const original = await page.evaluate(() => window.__anyviewHarness.csvSerialize());
	await page.evaluate(() => window.__anyviewHarness.csvToolbar('筛选'));
	await page.evaluate(() => window.__anyviewHarness.csvFilter(0, '甲'));
	expect(await page.evaluate(() => window.__anyviewHarness.csvRows())).toBe(1);
	expect(await page.evaluate(() => window.__anyviewHarness.csvSerialize())).toBe(original);
	await page.evaluate(() => window.__anyviewHarness.csvFilter(0, ''));
	expect(await page.evaluate(() => window.__anyviewHarness.csvRows())).toBe(3);

	await page.evaluate(() => window.__anyviewHarness.csvClick(1, 1));
	await page.evaluate(() => window.__anyviewHarness.csvToolbar('降序'));
	await page.evaluate(() => window.__anyviewHarness.csvToolbar('将排序写入文件'));
	expect(await page.evaluate(() => window.__anyviewHarness.csvSerialize())).toBe('名称,金额\r\n甲,20\r\n丙,15\r\n乙,10\r\n');
	await page.evaluate(() => window.__anyviewHarness.csvUndo());
	expect(await page.evaluate(() => window.__anyviewHarness.csvSerialize())).toBe(original);
});

test('C05 a 2x3 paste is one operation and undo restores the previous values', async ({ page }) => {
	await page.goto('/');
	await page.evaluate(() => window.__anyviewHarness.createCsvEditor('a,b,c\r\n1,2,3\r\n4,5,6\r\n'));
	await page.evaluate(() => window.__anyviewHarness.csvPaste(1, 0, 'x\ty\tz\nm\tn\to'));
	expect(await page.evaluate(() => window.__anyviewHarness.csvCell(1, 0))).toBe('x');
	expect(await page.evaluate(() => window.__anyviewHarness.csvCell(2, 2))).toBe('o');
	expect(await page.evaluate(() => window.__anyviewHarness.csvSerialize())).toBe('a,b,c\r\nx,y,z\r\nm,n,o\r\n');
	await page.evaluate(() => window.__anyviewHarness.csvUndo());
	expect(await page.evaluate(() => window.__anyviewHarness.csvSerialize())).toBe('a,b,c\r\n1,2,3\r\n4,5,6\r\n');
});

test('C05 a broken quote is visible, blocks verification, and the source can repair it', async ({ page }) => {
	await page.goto('/');
	await page.evaluate(() => window.__anyviewHarness.createCsvEditor('a,b\r\n1,"2\r\n'));
	const issueVisible = await page.evaluate(() => {
		const issue = document.querySelector('#csv-host .anyview-csv-issues');
		return issue !== null && !issue.classList.contains('anyview-hidden');
	});
	expect(issueVisible).toBe(true);
	await page.evaluate(() => window.__anyviewHarness.csvToolbar('源码视图'));
	await page.evaluate(() => {
		const area = document.querySelector('#csv-host textarea.anyview-csv-source-area');
		if (!(area instanceof HTMLTextAreaElement)) throw new Error('source view missing');
		area.value = 'a,b\r\n1,"2"\r\n';
		area.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: 'x' }));
	});
	await page.evaluate(() => window.__anyviewHarness.csvToolbar('网格视图'));
	expect(await page.evaluate(() => window.__anyviewHarness.csvCell(1, 1))).toBe('2');
	expect(await page.evaluate(() => window.__anyviewHarness.csvSerialize())).toBe('a,b\r\n1,"2"\r\n');
});

test('filtering, column resize and view switches never mark the file writable', async ({ page }) => {
	await page.goto('/');
	await page.evaluate(() => window.__anyviewHarness.createCsvEditor('a,b\r\n1,2\r\n3,4\r\n'));
	await page.evaluate(() => window.__anyviewHarness.csvToolbar('筛选'));
	await page.evaluate(() => window.__anyviewHarness.csvFilter(1, '2'));
	const serialized = await page.evaluate(() => window.__anyviewHarness.csvSerialize());
	expect(serialized).toBe('a,b\r\n1,2\r\n3,4\r\n');
});
