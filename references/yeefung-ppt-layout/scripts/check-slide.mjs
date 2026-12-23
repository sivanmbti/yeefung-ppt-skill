import {readFileSync} from "node:fs";
import {pathToFileURL} from "node:url";
import {existsSync} from "node:fs";
export const rules = JSON.parse(readFileSync(new URL("../references/layouts.json", import.meta.url), "utf8"));
// Detached layout skills retain the checked snapshot in layouts.json.
const library=new URL("../../yeefung-ppt-kit/references/palette.json",import.meta.url);
if(existsSync(library)){
  const {base,chart}=JSON.parse(readFileSync(library,"utf8"));
  for(const role of Object.keys(rules.colors)){
    const value=base[chart[role]??role];
    if(!value||value!==rules.colors[role])throw Error("颜色库与独立版快照不一致 "+role);
    rules.colors[role]=value;
  }
}
Object.freeze(rules.colors);
const weightedLength = value => Array.from(value).reduce((sum, char) => sum + (/\p{Script=Han}|[^\u0000-\u00ff]/u.test(char) ? 1 : 0.5), 0);
const normalize = value => value.toLowerCase().replace(/[\p{P}\s]/gu, "");
function intersects(a, b){
  return a.x < b.x+b.w && a.x+a.w > b.x && a.y < b.y+b.h && a.y+a.h > b.y;
}
export function validate(slide){
  const failures=[];
  const layout=rules.layouts[slide.layout];
  if(!layout) return ["未登记布局 "+slide.layout];
  const fields = {title:layout.titleMax,subtitle:layout.subtitleMax,chartTitle:layout.chartTitleMax,note:layout.noteMax,source:layout.sourceMax};
  for(const [name,limit] of Object.entries(fields)){
    const value=slide[name];
    if(typeof value!=="string" || !value.trim())failures.push(name+" 为空");
    else if(weightedLength(value)>limit)failures.push(name+" 超出 "+limit+" 个全角等效字符");
  }
  if(typeof slide.title==="string"&&typeof slide.subtitle==="string"){
    const count=slide.title.match(/\p{Nd}+(?:\.\p{Nd}+)?(?:\s*[\/／~～至–—-]\s*\p{Nd}+(?:\.\p{Nd}+)?)?\s*[%％]?/gu)?.length??0;
    if(count>(slide.titleMode==="comparison"?2:1))failures.push("标题数字组超限");
    if(normalize(slide.title)===normalize(slide.subtitle))failures.push("副标题重复标题");
  }
  const {metric,series}=slide;
  if(typeof series?.name!=="string"||!series.name.trim())failures.push("图表数据系列名称为空");
  if(!Number.isSafeInteger(metric?.passed)||!Number.isSafeInteger(metric?.total)||metric.total<=0||metric.passed<0||metric.passed>metric.total)failures.push("通过项和计划总量不合法");
  if(!Array.isArray(series?.labels)||!Array.isArray(series?.values)||series.labels.length!==series.values.length||series.labels.length<2||series.labels.length>layout.maxPeriods||series.labels.some(x=>typeof x!=="string"||!x.trim()||weightedLength(x)>8))failures.push("横轴标签或周期数量不合法");
  else if(series.values.some((x,i)=>!Number.isSafeInteger(x)||x<0||x>metric?.total||(i>0&&x<series.values[i-1]))||series.values.at(-1)!==metric?.passed)failures.push("累计值顺序或最后一期与重点数字不一致");
  const c=rules.canvas;
  const logo=layout.logo;
  const sizing=rules.logoSizing;
  if(logo.x!==1094||logo.y!==46||logo.w!==136||logo.h!==32||layout.boxes.title.pt!==12)failures.push("页眉尺寸或位置不统一");
  const expected=(c.width+c.height)/sizing.divisor;
  const clear=expected*sizing.clearSpaceFactor;
  const protectedLogo={x:logo.x-clear,y:logo.y-clear,w:logo.w+2*clear,h:logo.h+2*clear};
  if(Math.abs(logo.h-expected)>.1||Math.abs(logo.w/logo.h-sizing.visibleWidth/sizing.visibleHeight)>.002||protectedLogo.x<0||protectedLogo.y<0||protectedLogo.x+protectedLogo.w>c.width||protectedLogo.y+protectedLogo.h>c.height)failures.push("LOGO 比例、尺寸或净空不合规");
  const boxes=Object.entries(layout.boxes);
  if (slide.layout==="YF-DATA-01" && boxes.some(([key,b])=>b.role==="accent" && key!=="metric"))
    failures.push("数据页仅核心指标及其对应图形使用强调色");
  for(const [name,box] of boxes){
    const column=(box.x-c.margin)/(c.column+c.gutter);
    const span=(box.w+c.gutter)/(c.column+c.gutter);
    if(!Number.isInteger(column)||!Number.isInteger(span)||span<1||column<0||column+span>c.columns||box.y%c.baseline!==0)failures.push(name+" 未吸附栅格");
    if(box.x+box.w>c.width-c.margin||box.y+box.h>c.height||box.y<0)failures.push(name+" 超出版心");
    if(intersects(box,protectedLogo))failures.push(name+" 进入 LOGO 净空");
    if(box.pt!==undefined){
      const px=box.pt*4/3;
      if(box.pt<box.min||!rules.typography.fontPxSteps.includes(px)||!Object.hasOwn(rules.colors,box.role))failures.push(name+" 的字号档位或颜色角色不合规");
      if(!Number.isFinite(box.linePx)||box.linePx%c.baseline!==0||box.linePx<px||box.linePx>box.h)failures.push(name+" 的行高不合规");
    }
  }
  for(let i=0;i<boxes.length;i++)for(let j=i+1;j<boxes.length;j++){
    if(intersects(boxes[i][1],boxes[j][1]))failures.push(boxes[i][0]+" 与 "+boxes[j][0]+" 重叠");
  }
  for(const {upper,lower,role} of layout.spacingChecks??[]){
    const a=layout.boxes[upper], b=layout.boxes[lower];
    const gap=b.y-(a.y+a.h);
    if(!rules.spacing[role]?.includes(gap))failures.push(upper+" 与 "+lower+" 的间距 "+gap+" px 不符合 "+role);
  }
  return failures;
}
if(process.argv[1]&&pathToFileURL(process.argv[1]).href===import.meta.url){
  const path=process.argv[2];
  if(!path){console.error("用法: node scripts/check-slide.mjs <slide.json>");process.exit(2);}
  const errors=validate(JSON.parse(readFileSync(path,"utf8").replace(/^\uFEFF/,"")));
  if(errors.length){console.error(errors.join("\n"));process.exitCode=1;}
  else console.log("通过：版式、字段、数据与 LOGO 净空");
}

