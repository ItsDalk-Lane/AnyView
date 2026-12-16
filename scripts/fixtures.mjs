// Generates the public synthetic text fixtures used by the test suites.
// Binary office and PDF samples are built by their own generators under
// scripts/ so their real container structure can be verified independently.
import { mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';

const root = new URL('../tests/fixtures/source/', import.meta.url);
const base = root.pathname;

const files = {
	'空白.txt': '',
	'中文.txt': '\uFEFF第一行\r\n\t第二行 😀\r\n',
	'混合.txt': 'A\r\nB\nC\rD',
	'示例.py': 'print("只显示文本")\n',
	'客户.csv': '编号,姓名,备注\r\n001,李明,"西安,南"\r\n002,王红,"一行\r\n二行 ""好"""\r\n',
	'交互.html': '<!doctype html><button id="n">0</button><script>const b=document.querySelector("#n");b.addEventListener("click",()=>b.textContent=String(Number(b.textContent)+1))</script>',
	'重复/中文.txt': '另一份',
	'A.TXT': 'uppercase extension\n',
	'无扩展名': 'plain bytes without extension\n',
	'空行.csv': 'a,b\r\n\r\nc,d\r\n',
	'重复列名.csv': 'a,a,,\r\n1,2,3\r\n',
	'末行无换行.csv': 'x,y\r\n1,2',
	'公式注入.csv': '名称,值\r\n=1+1,001234567890123456789\r\n-2,@handle\r\n',
	'样式.css': 'body { color: #123; }\n',
};

await mkdir(join(base, '重复'), { recursive: true });
for (const [name, content] of Object.entries(files)) {
	await writeFile(join(base, name), content, { flag: 'w' });
}
console.log(`fixtures written to ${base}`);
