import {readFileSync,writeFileSync} from "node:fs";
import {rules,validate} from "./check-slide.mjs";

const [inputPath,outputPath]=process.argv.slice(2);
if(!inputPath||!outputPath){
  console.error("用法: node scripts/render-html.mjs <稿件.json> <输出路径.html>");
  process.exit(2);
}
const input=JSON.parse(readFileSync(inputPath,"utf8").replace(/^\uFEFF/,""));
const errors=validate(input);
if(errors.length){
  console.error(errors.join("\n"));
  process.exit(1);
}
if(input.layout!=="YF-DATA-01")throw Error("当前 HTML 渲染器仅登记 YF-DATA-01");

const {canvas,colors,font,typography}=rules;
const {boxes,logo}=rules.layouts[input.layout];
const escape=value=>String(value).replace(/[&<>"']/g,ch=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"})[ch]);
const position=box=>`left:${box.x}px;top:${box.y}px;width:${box.w}px;height:${box.h}px`;
const logoSvg=readFileSync(new URL("../../../assets/yeefung-logo-blue.svg",import.meta.url),"utf8")
  .replaceAll('fill="#002FA7"','fill="currentColor"')
  .replace(' id="YFLOGO"','')
  .replace("<svg ",`<svg role="img" aria-label="怡丰 Yeefung" class="part slide-logo" style="${position(logo)};color:var(--logo-color)" `);
const fields={
  title:["h1",input.title,true],subtitle:["p",input.subtitle,false],
  metric:["p",input.metric.passed,true],denominator:["p",`项通过，计划共 ${input.metric.total} 项`,false],
  note:["p",input.note,false],chartTitle:["h2",input.chartTitle,true],source:["footer",input.source,false],
};
const content=Object.entries(fields).map(([key,[tag,value,bold]])=>{
  const box=boxes[key];
  return `<${tag} class="part${bold?" strong":""}" style="${position(box)};color:${colors[box.role]};font-size:${box.pt*4/3}px;line-height:${box.linePx}px">${escape(value)}</${tag}>`;
}).join("\n");

const diagram=boxes.chart;
const plot={left:40,right:diagram.w-15,top:16,bottom:diagram.h-48};
const totalSteps=5;
const maxValue=Math.max(5,Math.ceil((Math.max(...input.series.values)+1)/totalSteps)*totalSteps);
const yValue=value=>plot.bottom-(plot.bottom-plot.top)*value/maxValue;
const shapes=[],labels=[];
for(let i=0;i<=totalSteps;i++){
  const value=i*maxValue/totalSteps;
  const y=yValue(value);
  shapes.push(`<line x1="${plot.left}" x2="${plot.right}" y1="${y}" y2="${y}" stroke="${colors.rule}"/>`);
  labels.push(`<span class="tick y" style="top:${y-12}px">${value}</span>`);
}
const stride=(plot.right-plot.left)/input.series.values.length;
const barWidth=stride*.49;
for(const [index,value] of input.series.values.entries()){
  const x=plot.left+stride*(index+.5),y=yValue(value);
  const fill=index===input.series.values.length-1?colors.accent:colors.barMuted;
  shapes.push(`<rect x="${x-barWidth/2}" y="${y}" width="${barWidth}" height="${plot.bottom-y}" fill="${fill}"/>`);
  labels.push(`<span class="tick datum" style="left:${x}px;top:${y-29}px">${value}</span>`);
  labels.push(`<span class="tick x" style="left:${x}px;top:${plot.bottom+12}px">${escape(input.series.labels[index])}</span>`);
}
const chartAlt=escape([input.series.name,...input.series.labels.map((label,i)=>`${label}，${input.series.values[i]} 项`)].join("。"));
const chart=`<figure role="img" aria-label="${chartAlt}" style="${position(diagram)}">
<svg width="${diagram.w}" height="${diagram.h}" viewBox="0 0 ${diagram.w} ${diagram.h}" aria-hidden="true">${shapes.join("")}</svg>
<div aria-hidden="true">${labels.join("")}</div>
</figure>`;

const values={TITLE:escape(input.title),LAYOUT:input.layout,WIDTH:canvas.width,HEIGHT:canvas.height,FONT:`"${font}"`,
  PAPER:colors.paper,SURFACE:colors.surface,ACCENT:colors.accent,MUTED:colors.muted,INK:colors.ink,
  CHART_FONT:typography.chartLabelPx,CHART_LINE:typography.chartLinePx,LOGO:logoSvg,CONTENT:content,CHART:chart};
const template=readFileSync(new URL("../assets/templates/YF-DATA-01.html",import.meta.url),"utf8");
const html=template.replace(/\{\{([A-Z_]+)\}\}/g,(_,token)=>{
  if(!Object.hasOwn(values,token))throw Error("未知模板字段 "+token);
  return values[token];
});
writeFileSync(outputPath,html,"utf8");
console.log("已生成 "+outputPath);

