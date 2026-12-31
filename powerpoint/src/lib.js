'use strict';
const LiveData = (() => {
  // Excel uses tab separators and RFC-style doubled quotes for multi-line cells.
  function parse(raw) {
    raw=raw.replace(/^\uFEFF/,'').replace(/\r\n?/g,'\n').replace(/\n+$/,'');
    if(!raw.trim())return [];
    const sep=raw.includes('\t')?'\t':',';
    let rows=[],row=[],v='',quoted=false;
    for(let i=0;i<=raw.length;i++){
      const c=raw[i]??'\n';
      if(quoted){
        if(c==='"' && raw[i+1]==='"'){v+='"';i++;}
        else if(c==='"')quoted=false;
        else v+=c;
      }else if(c==='"' && !v)quoted=true;
      else if(c===sep||c==='\n'){
        row.push(v===''?null:v);v='';
        if(c==='\n'){rows.push(row);row=[];}
      }else v+=c;
    }
    if(quoted)throw Error('还有未闭合的双引号。');
    const cols=rows[0].length, bad=rows.findIndex(r=>r.length!==cols);
    if(bad>=0)throw Error('第 '+(bad+1)+' 行列数不一致，请检查空格、制表符或逗号。');
    if(cols>200||rows.length>5000||rows.length*cols>50000)throw Error('数据最多 5000 行、200 列，合计不超过 5 万个单元格。');
    return rows;
  }
  function tsv(rows){return rows.map(row=>row.map(val=>{
    const s=String(val??'');return /["\t,\r\n]/.test(s)?'"'+s.replaceAll('"','""')+'"':s;
  }).join('\t')).join('\n');}
  function col(n){let name='';while(n>0){name=String.fromCharCode(65+(n-1)%26)+name;n=Math.floor((n-1)/26);}return name;}
  function target(ref){return ref?.slideId?{slideId:ref.slideId,ids:ref.shapes.map(s=>s.id)}:{};}
  function escape(s){return String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'})[c]);}
  const example=[['月份','实际','目标'],['1月',86,100],['2月',103,105],['3月',128,115],['4月',142,130]];
  return {parse,tsv,target,col,escape,example};
})();
if(typeof module!=='undefined')module.exports=LiveData;
