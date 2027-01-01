#!/usr/bin/env node
// 公開アドレス（shared-folder-sync.giga-school.com）の一番上を開いた人を、案内のページへ送れているかを見る。
//
//   node tools/check-entry.mjs      （npm run verify の中で走る）
//
// index.html は GAS の型紙なので、GitHub Pages からそのまま開くと、飾りも動きも無い画面が出る。
// ポータルの「開く」は、その画面につながっていた。
import { existsSync, readFileSync } from 'node:fs';

const at = (name) => new URL('../' + name, import.meta.url);
const read = (name) => readFileSync(at(name), 'utf8');
const bad = [];

const page = read('index.html');
if (!page.includes("location.replace('about.html')")) bad.push('index.html に、案内のページへ送る 1 行が無い');
if (!existsSync(at('about.html'))) bad.push('about.html が無い');

// GAS の上では、囲みの中は出力されない。囲みの外に出ると、だれもアプリを開けなくなる
const onGas = page.replace(/<\? if \(false\) \{ \?>[\s\S]*?<\? \} \?>/g, '');
if (onGas.includes('location.replace')) bad.push('GAS の画面まで、案内のページへ送られてしまう');
if (/<\?|\?>/.test(onGas.replace(/<\?!?=[\s\S]*?\?>/g, ''))) bad.push('index.html に、差し込みのほかの型紙の命令が残っている');

// 案内のページの手順に、画面が読みこむ HTML が全部のっている（1 つでも足りないと、画面が開かない）
const needed = ['index', ...[...page.matchAll(/createHtmlOutputFromFile\('(\w+)'\)/g)].map((m) => m[1])].sort();
const step = /次の (\d+) つを同じ名前で作り[\s\S]*?<\/li>/.exec(existsSync(at('about.html')) ? read('about.html') : '');
const listed = step ? [...step[0].matchAll(/<code>(\w+)<\/code>/g)].map((m) => m[1]).sort() : [];
if (needed.join() !== listed.join() || Number(step && step[1]) !== needed.length) bad.push(`手順のファイルが合わない（要るもの: ${needed.join('・')} ／ のっているもの: ${listed.join('・')}）`);

if (bad.length) { console.error('❌ 公開アドレスの入口\n  ' + bad.join('\n  ')); process.exit(1); }
console.log(`✅ 公開アドレスを開いた人は、案内のページへ送られる（手順の HTML は ${needed.length} つ）`);
