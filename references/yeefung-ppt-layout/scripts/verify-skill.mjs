import assert from "node:assert/strict";
import {spawnSync} from "node:child_process";
import {mkdtempSync,readFileSync,rmSync,rmdirSync,writeFileSync} from "node:fs";
import {tmpdir} from "node:os";
import {join} from "node:path";
import {fileURLToPath} from "node:url";
import {rules,validate} from "./check-slide.mjs";

const url=relative=>new URL(relative,import.meta.url);
const sample=JSON.parse(readFileSync(url("../examples/status-data.json"),"utf8"));
assert.deepEqual(validate(sample),[],"合规样例应通过");
assert.match(validate({...sample,layout:"YF-VOID-01"}).join("\n"),/未登记/);
assert.match(validate({...sample,title:"通过 18 项，计划 24 项"}).join("\n"),/数字组超限/);
assert.match(validate({...sample,subtitle:sample.title}).join("\n"),/副标题重复/);

const layout=rules.layouts[sample.layout];
const originalRole=layout.boxes.note.role;
layout.boxes.note.role="accent";
try { assert.match(validate(sample).join(" "),/强调色/); }
finally { layout.boxes.note.role=originalRole; }
const y=layout.boxes.note.y;
layout.boxes.note.y=y-8;
try {
  assert.match(validate(sample).join("\n"),/间距 40 px/);
} finally{
  layout.boxes.note.y=y;
}

for(const id of Object.keys(rules.layouts)){
  assert.match(readFileSync(url(`../assets/templates/${id}.html`),"utf8"),/data-layout/);
  const pptx=readFileSync(url(`../assets/templates/${id}.pptx`));
  assert.equal(pptx.readUInt32LE(0),0x04034b50,`PPTX 包无效：${id}`);
}

const directory=mkdtempSync(join(tmpdir(),"yeefung-ppt-"));
const input=join(directory,"input.json");
const output=join(directory,"output.html");
try {
  const renderer=fileURLToPath(url("./render-html.mjs"));
  const updated={...sample,title:"现场测试 A < B",metric:{...sample.metric,passed:20},
    series:{...sample.series,values:[6,11,15,20]}};
  writeFileSync(input,JSON.stringify(updated));
  const good=spawnSync(process.execPath,[renderer,input,output],{encoding:"utf8"});
  assert.equal(good.status,0,good.stderr);
  const html=readFileSync(output,"utf8");
  assert.match(html,/现场测试 A &lt; B/);
  assert.match(html,/data-layout="YF-DATA-01"/);
  assert.match(html,/第 4 周，20 项/);
  assert.match(html,/class="part slide-logo"/);
  assert.doesNotMatch(html,/\{\{[A-Z_]+\}\}/);

  updated.metric.passed=21;
  writeFileSync(input,JSON.stringify(updated));
  const bad=spawnSync(process.execPath,[renderer,input,output],{encoding:"utf8"});
  assert.equal(bad.status,1,bad.stderr);
  assert.match(bad.stderr,/最后一期/);
  assert.equal(readFileSync(output,"utf8"),html,"非法稿件不应覆盖上次有效输出");
}finally{
  rmSync(input,{force:true});
  rmSync(output,{force:true});
  rmdirSync(directory);
}
console.log("通过：登记样页、内容与栅格校验、HTML 替换及无效数据拦截");

const registry=readFileSync(url("../references/layout-registry.md"),"utf8");
import {existsSync} from "node:fs";
if(existsSync(url("../../yeefung-ppt-kit/"))){
const catalog=readFileSync(url("../../yeefung-ppt-kit/references/adaptation.md"),"utf8");
assert.ok(catalog.includes("| 正常状态 | 极限状态 | 缺失状态 | 超限处理 |"));
const ids=[...registry.matchAll(/^\|\s*(YF-[\w-]+)\s*\|/gm)].map(m=>m[1]);
assert.ok(ids.length && new Set(ids).size===ids.length);
for(const id of ids){
 const rows=catalog.split("\n").map(line=>line.split("|").map(v=>v.trim())).filter(row=>row[1]===id);
 assert.equal(rows.length,1,id+" 需要唯一适配规则");
 assert.ok(rows[0].length===7 && rows[0].slice(2,6).every(v=>v && !/^(待定|待补|TBD|[-—]+)$/i.test(v)),id+" 四态定义不完整");
}
console.log("四态定义覆盖",ids);
}else console.warn("独立安装，未检查四态规则，不能据此确认版式");
for(const n of [1,2,6,7]){
 const series={...sample.series,labels:Array.from({length:n},(_,i)=>String(i+1)),values:Array(n).fill(sample.metric.passed)};
 assert.equal(validate({...sample,series}).length===0,n>=2&&n<=6);
}
console.log("数据页 1/2/6/7 期通过");

