/*
 * Reconcile a live weekly floorplan against authoritative Event Staffing
 * and Catering Menus reports. Operates only on individual worksheet XML parts.
 * Never changes the original workbook, staffing tabs, or unrelated rows.
 */
const DAY_NAMES=["Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"];
const EVENT_ROWS=[[4,8],[9,13],[20,24],[25,29],[36,40],[41,45]];
function loc(a){const m=/^([A-Z]+)(\d+)$/.exec(a);if(!m)return null;return {c:[...m[1]].reduce((v,ch)=>v*26+ch.charCodeAt(0)-64,0),r:+m[2]}}
function col(c){let s="";while(c){c--;s=String.fromCharCode(65+c%26)+s;c=Math.floor(c/26)}return s}
function ref(a){return col(a.c1)+a.r1+":"+col(a.c2)+a.r2}
function areaFromRef(s){const [a,b=a]=s.split(":"),x=loc(a),y=loc(b);return {c1:x.c,c2:y.c,r1:x.r,r2:y.r}}
function hit(a,b){return a.c1<=b.c2&&a.c2>=b.c1&&a.r1<=b.r2&&a.r2>=b.r1}
function contains(a,c,r){return c>=a.c1&&c<=a.c2&&r>=a.r1&&r<=a.r2}
function subtract(a,b){if(!hit(a,b))return [a];const k={c1:Math.max(a.c1,b.c1),c2:Math.min(a.c2,b.c2),r1:Math.max(a.r1,b.r1),r2:Math.min(a.r2,b.r2)};const x=[];if(a.r1<k.r1)x.push({...a,r2:k.r1-1});if(k.r2<a.r2)x.push({...a,r1:k.r2+1});if(a.c1<k.c1)x.push({c1:a.c1,c2:k.c1-1,r1:k.r1,r2:k.r2});if(k.c2<a.c2)x.push({c1:k.c2+1,c2:a.c2,r1:k.r1,r2:k.r2});return x}
function normalized(s){return String(s||"").normalize("NFKD").replace(/[\u0300-\u036f]/g,"").toLowerCase().replace(/[’‘]/g,"'").replace(/[^a-z0-9]/g,"")}
function decode(s){return String(s||"").replace(/&(?:amp|lt|gt|quot|apos|#(\d+)|#x([a-f0-9]+));/gi,(m,dec,hex)=>dec?String.fromCharCode(+dec):hex?String.fromCharCode(parseInt(hex,16)):({"&amp;":"&","&lt;":"<","&gt;":">","&quot;":'"',"&apos;":"'"}[m]||m))}
function encode(s){return String(s??"").replace(/[&<>"']/g,ch=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&apos;"}[ch]))}
function readShared(xml){return [...String(xml||"").matchAll(/<si(?:\s[^>]*)?>[\s\S]*?<\/si>/g)].map(m=>decode([...m[0].matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(t=>t[1]).join("")))}
function readCellNodes(xml,shared,plotOnly=false){
  const result=new Map();
  const re=/<c\b(?=[^>]*\br="([A-Z]{1,3}\d+)")[^>]*\/>|<c\b(?=[^>]*\br="([A-Z]{1,3}\d+)")[^>]*>[\s\S]*?<\/c>/g;
  for(const m of xml.matchAll(re)){
    const address=m[1]||m[2];
    if(plotOnly){
      const parts=address.match(/^([A-Z]{1,3})(\d+)$/);
      const row=Number(parts?.[2]),letters=parts?.[1]||"";
      let column=0;for(let i=0;i<letters.length;i++)column=column*26+letters.charCodeAt(i)-64;
      if(column<5||column>38||row<4||row>45)continue;
    }
    const tag=m[0],type=(tag.match(/\bt="([^"]+)"/)||[])[1]||"",s=+(tag.match(/\bs="(\d+)"/)||[])[1]||0;
    const v=(tag.match(/<v>([\s\S]*?)<\/v>/)||[])[1]||"";
    const rich=[...tag.matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(x=>x[1]).join("");
    const text=type==="s"?(shared[+v]||""):type==="inlineStr"?decode(rich):type==="str"?decode(v):"";
    result.set(address,{tag,style:s,text});
  }
  return result;
}
function parseExistingEvent(text){
  const lines=String(text||"").split(/\r?\n/).map(x=>x.trim()).filter(Boolean);
  if(lines.length<2||!lines.some(x=>/\b\d+\s*ppl\b/i.test(x)))return null;
  const guests=(text.match(/(\d+)\s*ppl\b/i)||[])[1];
  // The same concise buffet labels as CSV/BEO import. Accept combinations
  // when reading already-populated masters, so package changes are detected.
  const packageNames=/^(?:FX|Flex|Fajita|Smokehouse|Pleaser|Youth|Field Trip|Ultimate|Ult Bites|Premium|MVB|Buffet|Internal|Taster|Fan Fave|Fairway Feast|Breakfast|Rise & Shine|Continental|Taste of TG|Cantina|Festive Fare|Chefs Table|Modern Med)$/i;
  const packageLine=lines.find(x=>x.split(/\s+\+\s+/).every(part=>packageNames.test(part)))||"";
  const extra=lines.filter((x,i)=>i>0&&( /^(?:EAO|EA |EA:|EA Bar|EA Host|.*(?:HH\d+|online learning))/i.test(x)||/\b(?:EAO|EA Bar)\s*[-:]/i.test(x)));
  return {name:lines[0],guests:guests?+guests:null,package:packageLine,description:lines.slice(1),extra};
}
function eventInfo(area,text){
  const p=parseExistingEvent(text);if(!p)return null;
  const floor=area.r1>=36?1:area.r1>=20?2:3;
  return {...p,area,floor,bays:floor*100+area.c1-4+"-"+(floor*100+area.c2-4),startRow:area.r1};
}
function findRange(value){
  const m=String(value||"").match(/\b(\d{1,4})\s*[-–]\s*(\d{1,4})\b/);
  return m?m[1].replace(/^0+(?=\d)/,"")+"-"+m[2].replace(/^0+(?=\d)/,""):"";
}
function roomLabel(value){
  return (String(value||"").match(/\b(?:Full Sig|Sig N\+S|Sig S|Sig N|LL|UL|Terrace)\b/i)||[])[0]||"";
}
function timeLabel(s){const [h,m]=String(s||"").split(":").map(Number);if(!Number.isFinite(h))return "";return (h%12||12)+(m?String(m).padStart(2,"0"):"")}
function desiredText(e,displayLines,old){
  const lines=displayLines(e);
  // Preserve the staffing/EA notes attached to an existing event when it moves.
  for(const line of old?.extra||[])if(!lines.some(x=>normalized(x)===normalized(line)))lines.push(line);
  return lines.join("\n");
}
function matchEvent(e,old){
  const name=normalized(e.name),known=normalized(old.name);
  if(!name||!known)return false;
  if(name===known)return true;
  // Some workbooks omit an exclamation mark, possessive, "Event!", etc.
  return Math.min(name.length,known.length)>=9&&
    (name.startsWith(known)||known.startsWith(name))&&
    Math.min(name.length,known.length)/Math.max(name.length,known.length)>0.83;
}
function pickRow(e,range,staffAreas,protectedEvents,reserved,preferred){
  const floor=Math.floor(range.start/100),part=(e.start&&e.end&&(Number(e.start.slice(0,2))>=16||Number(e.end.slice(0,2))>=19))?"PM":"AM";
  const top=({3:4,2:20,1:36}[floor])+(part==="PM"?5:0);
  // Only a booking already occupying these EXACT bays in this same AM/PM
  // section may retain its custom-height merged block. A full-height (4/5
  // row) block is intentional in some uploaded weekly floorplans. Never
  // generate that size for a new event or after changing bays/periods.
  if(preferred&&preferred.c1===4+range.start%100&&preferred.c2===4+range.end%100&&
     preferred.r1>=top&&preferred.r2<=top+4&&
     !protectedEvents.some(x=>hit(x.area,preferred))&&
     !reserved.some(x=>hit(x,preferred))){
    return {...preferred};
  }
  const count=preferred?.r2-preferred?.r1+1===2?2:3; // Keep existing 2-high stack handling; never invent a 4/5-high block.
  const candidates=[];
  // An old position is only a hint for newly laid-out cells, not license to
  // retain its old size after a bay/period change.
  if(preferred&&preferred.r1>=top&&preferred.r1+count-1<=top+4)candidates.push(preferred.r1);
  for(const row of count===2?[top,top+2,top+3,top+1]:[top,top+2,top+1])if(!candidates.includes(row))candidates.push(row);
  for(const row of candidates){
    if(row+count-1>top+4)continue;
    const area={c1:4+range.start%100,c2:4+range.end%100,r1:row,r2:row+count-1};
    if(protectedEvents.some(x=>hit(x.area,area))||reserved.some(x=>hit(x,area)))continue;
    // A staffing block may be divided, but its assignment must have room to stay.
    if(staffAreas.some(x=>hit(x.area,area)&&!subtract(x.area,area).length&&x.cell.text.trim()))continue;
    return area;
  }
  return null;
}
function floorBayBand(area){
  return area.c1>=5&&area.c2<=38&&[
    [4,13],[20,29],[36,45]
  ].some(([top,bottom])=>area.r1>=top&&area.r2<=bottom);
}
function staffFragment(pieces){
  // Prefer a usable, wide lower section. Avoid a narrow side sliver which
  // would wrap a staff name vertically even though a full-width lower
  // fragment is available.
  const width=x=>x.c2-x.c1+1,area=x=>width(x)*(x.r2-x.r1+1);
  const maxWidth=Math.max(...pieces.map(width));
  const enough=x=>width(x)>=Math.min(3,maxWidth);
  return pieces.slice().sort((a,b)=>
    Number(enough(b))-Number(enough(a))||
    b.r2-a.r2||
    area(b)-area(a)||
    width(b)-width(a)
  )[0];
}
function parseBays(s){
  const ranges=[];
  for(const m of String(s||"").matchAll(/(\d{3})(?:\s*[-–]\s*(\d{3}))?/g)){
    const a=+m[1],b=+(m[2]||m[1]);if(a>b||Math.floor(a/100)!==Math.floor(b/100)||a%100<1||b%100>34)continue;
    ranges.push({start:a,end:b});
  }
  return ranges;
}
function setCell(xml,updates){
  const seen=new Set();
  xml=xml.replace(/<c\b(?=[^>]*\br="([A-Z]{1,3}\d+)")[^>]*\/>|<c\b(?=[^>]*\br="([A-Z]{1,3}\d+)")[^>]*>[\s\S]*?<\/c>/g,(all,a,b)=>{
    const key=a||b,u=updates.get(key);
    if(!u)return all;seen.add(key);return u;
  });
  const missing=[...updates].filter(([key])=>!seen.has(key));
  if(!missing.length)return xml;
  const rows=new Map();
  for(const [address,value] of missing){
    const p=loc(address);if(!rows.has(p.r))rows.set(p.r,[]);
    rows.get(p.r).push([p.c,address,value]);
  }
  xml=xml.replace(/<row\b[^>]*\br="(\d+)"[^>]*>[\s\S]*?<\/row>/g,(block,n)=>{
    const entries=rows.get(+n);if(!entries)return block;
    rows.delete(+n);
    let b=block;
    for(const [colIndex,_,tag] of entries.sort((a,b)=>b[0]-a[0])){
      const next=[...b.matchAll(/<c\b[^>]*\br="([A-Z]{1,3}\d+)"/g)].find(x=>loc(x[1]).c>colIndex);
      if(next)b=b.slice(0,next.index)+tag+b.slice(next.index);
      else b=b.replace("</row>",tag+"</row>");
    }
    return b;
  });
  if(rows.size){const extra=[...rows].sort((a,b)=>a[0]-b[0]).map(([r,entries])=>'<row r="'+r+'">'+entries.sort((a,b)=>a[0]-b[0]).map(x=>x[2]).join("")+'</row>').join("");xml=xml.replace("</sheetData>",extra+"</sheetData>")}
  return xml;
}
function eventCell(ref,text,style){return '<c r="'+ref+'" s="'+style+'" t="inlineStr"><is><t xml:space="preserve">'+encode(text)+'</t></is></c>'}
function blankCell(ref,style){return '<c r="'+ref+'" s="'+style+'"/>'}

function centerRemainingText(cells,updates,styles){
  // Do not leave unmerged singleton staff labels or imported notes with a
  // different alignment from the rest of the floor plan.
  for(const [addr,cell] of cells){
    if(updates.has(addr)||!cell.text.trim())continue;
    const p=loc(addr);
    if(!p||p.c<5||p.c>38||!EVENT_ROWS.some(([a,b])=>p.r>=a&&p.r<=b))continue;
    updates.set(addr,relocateOriginalCell(cell,addr,styles.center(cell.style)));
  }
}
function relocateOriginalCell(cell,newAddress,newStyle){
  // Keep the original cell body (shared string, formulas, inline rich-text
  // runs, and character-level formatting) intact. Only the cell position and
  // aligned style index are changed.
  let tag=cell.tag.replace(/\br="[A-Z]{1,3}\d+"/,'r="'+newAddress+'"');
  if(/\bs="\d+"/.test(tag))tag=tag.replace(/\bs="\d+"/,'s="'+newStyle+'"');
  else tag=tag.replace(/<c\b/,'<c s="'+newStyle+'"');
  return tag;
}

function mergeUnoccupiedSections(existing,sourceCells,updatedCells,styles,authoredBands){
  // A partially staffed/current floorplan is not permission to merge all its
  // open bay cells. Only auto-complete a zone if the SOURCE already has an
  // intentionally pre-merged blank section within that exact AM/PM band.
  // Otherwise keep the original individual empty cells unchanged.
  if(!authoredBands.size)return [];
  // A source floorplan can contain standalone grid cells where the event area
  // should be one blank merged section. Join only genuinely empty bay cells
  // inside each floor's AM or PM zone. Pre-existing merges and any populated
  // cells (including moved staff names) are protected.
  const occupied=new Set();
  const key=(c,r)=>c+":"+r;
  for(const m of existing){
    if(m.c2<5||m.c1>38)continue;
    for(let r=m.r1;r<=m.r2;r++)for(let c=Math.max(m.c1,5);c<=Math.min(m.c2,38);c++)
      occupied.add(key(c,r));
  }
  const valuePresent=tag=>/<(?:v|is|f)\b/.test(tag||"");
  for(const [address,cell] of sourceCells){
    const p=loc(address);if(!p||p.c<5||p.c>38)continue;
    const edited=updatedCells.get(address);
    if(valuePresent(edited===undefined?cell.tag:edited))occupied.add(key(p.c,p.r));
  }
  for(const [address,tag] of updatedCells){
    if(!valuePresent(tag))continue;
    const p=loc(address);if(p&&p.c>=5&&p.c<=38)occupied.add(key(p.c,p.r));
  }
  const free=(c,r)=>!occupied.has(key(c,r));
  // A master can have 75,000+ cells per tab. The rectangle search asks
  // about each original boundary many times; style parsing must happen once.
  const edgeCache=new Map();
  const hard=(c1,r1,c2,r2,side)=>{
    if(typeof styles.hardDivider!=="function")return false;
    const key=c1+":"+r1+":"+c2+":"+r2+":"+side;
    if(edgeCache.has(key))return edgeCache.get(key);
    const a=sourceCells.get(col(c1)+r1)?.style??0;
    const b=sourceCells.get(col(c2)+r2)?.style??0;
    const result=styles.hardDivider(a,b,side);
    edgeCache.set(key,result);
    return result;
  };
  const result=[];
  for(const [top,bottom] of EVENT_ROWS){
    if(!authoredBands.has(top))continue;
    for(let row=top;row<=bottom;row++)for(let c=5;c<=38;c++){
      if(!free(c,row))continue;
      let best={c1:c,c2:c,r1:row,r2:row},maxArea=1;
      // Grow each rectangle from this empty top-left cell. Respect visible
      // section dividers in the uploaded workbook, never only cell gridlines.
      for(let right=c;right<=38;right++){
        if(!free(right,row)||right>c&&hard(right-1,row,right,row,"vertical"))break;
        for(let bottomRow=row;bottomRow<=bottom;bottomRow++){
          let canGrow=true;
          for(let x=c;x<=right;x++){
            if(!free(x,bottomRow)||(bottomRow>row&&hard(x,bottomRow-1,x,bottomRow,"horizontal"))){
              canGrow=false;break;
            }
          }
          if(!canGrow)break;
          const candidate=(right-c+1)*(bottomRow-row+1);
          if(candidate>maxArea||(candidate===maxArea&&bottomRow-row>best.r2-best.r1)){
            maxArea=candidate;best={c1:c,c2:right,r1:row,r2:bottomRow};
          }
        }
      }
      for(let y=best.r1;y<=best.r2;y++)for(let x=best.c1;x<=best.c2;x++)
        occupied.add(key(x,y));
      if(best.c1!==best.c2||best.r1!==best.r2)result.push(best);
    }
  }
  return result;
}
function authoredBlankBands(merges,cells){
  const result=new Set();
  for(const area of merges){
    if(area.c1<5||area.c2>38)continue;
    // Event areas that cross AM/PM are not intentional blank sections.
    const zone=EVENT_ROWS.find(([top,bottom])=>area.r1>=top&&area.r2<=bottom);
    if(!zone)continue;
    const anchor=cells.get(col(area.c1)+area.r1);
    if(anchor?.text?.trim())continue; // Staff/event sections aren't blank.
    result.add(zone[0]);
  }
  return result;
}

export function reconcileDay(xml,shared,events,styles,displayLines,options={}){
  const cells=readCellNodes(xml,shared,true);
  const mergeNodes=[...xml.matchAll(/<mergeCell\b[^>]*ref="([^"]+)"[^>]*\/>/g)].map(m=>areaFromRef(m[1]));
  // Decide from the original workbook, before adding or moving any events.
  const authoredBands=authoredBlankBands(mergeNodes,cells);
  const original=[];
  for(const m of mergeNodes){
    const address=col(m.c1)+m.r1,cell=cells.get(address);
    if(!cell?.text)continue;
    const info=eventInfo(m,cell.text);
    if(info&&m.c1>=5&&m.c2<=38&&EVENT_ROWS.some(([a,b])=>m.r1>=a&&m.r2<=b))original.push({...info,cell,address,status:styles.bookingStatus?.(cell.style)||""});
  }
  const active=events.filter(e=>e.status!=="Lost");
  const lostReports=events.filter(e=>e.status==="Lost");
  // An explicit lost row never becomes a new plotted event. Missing events
  // are treated as lost only for recognized tentative fills on report-covered
  // dates, and only when neither report contains a matching opportunity.
  const lost=original.filter(o=>o.status==="Tentative"&&
    !active.some(e=>matchEvent(e,o))&&(
      lostReports.some(e=>matchEvent(e,o))||
      (options.missingIsLost&&!options.reportNames?.some(name=>matchEvent({name},o)))
    ));
  const lostSet=new Set(lost);
  const matched=new Map(),used=new Set(lost);
  for(const e of active){
    const matches=original.filter(o=>!used.has(o)&&matchEvent(e,o));
    if(matches.length===1){matched.set(e,matches[0]);used.add(matches[0])}
  }
  const protectedEvents=original.filter(o=>!used.has(o));
  const staff=mergeNodes.flatMap(area=>{
    const address=col(area.c1)+area.r1,cell=cells.get(address);
    if(!cell?.text.trim()||original.some(o=>o.address===address))return [];
    if(!floorBayBand(area))return [];
    return [{area,cell,address}];
  });
  const changes=lost.map(o=>({name:o.name,type:"status",before:"Tentative",after:"Lost"}))
    .filter((change,i,all)=>all.findIndex(x=>normalized(x.name)===normalized(change.name))===i);
  const warnings=[],planned=[],reserved=[];
  for(const e of active){
    const old=matched.get(e),bays=parseBays(e.bays);
    if(!bays.length){warnings.push(e.name+": no assigned bays");continue}
    const ranges=bays.map(range=>pickRow(e,range,staff,protectedEvents,reserved,old?.area));
    if(ranges.some(x=>!x)){warnings.push(e.name+": could not place without overwriting another event/staff assignment");continue}
    ranges.forEach(r=>reserved.push(r));
    if(old){
      if(old.status==="Tentative"&&e.status==="Definite")
        changes.push({name:e.name,type:"status",before:"Tentative",after:"Definite"});
      if(old.guests!==null&&e.guests!==null&&old.guests!==e.guests)
        changes.push({name:e.name,type:"guests",before:old.guests+"ppl",after:e.guests+"ppl"});
      const oldBays=old.bays,updatedBays=bays.map(x=>x.start+"-"+x.end).join(", ");
      if(normalized(oldBays)!==normalized(updatedBays))
        changes.push({name:e.name,type:"bays",before:oldBays,after:updatedBays});
      if(old.package&&e.package&&normalized(old.package.replace(/^FX$/i,"Flex").replace(/^Ult Bites$/i,"Ultimate"))!==normalized(e.package))
        changes.push({name:e.name,type:"package",before:old.package,after:e.package});
      const oldTime=findRange(old.description.join(" | "));
      const newLabel=displayLines(e).slice(1);
      const newTime=findRange(newLabel[0]||"");
      if(oldTime&&newTime&&oldTime!==newTime)
        changes.push({name:e.name,type:"time",before:oldTime,after:newTime});
      const previousRoom=roomLabel(old.description.join(" "));
      const updatedRoom=e.space||"";
      if(previousRoom&&updatedRoom&&normalized(previousRoom)!==normalized(updatedRoom))
        changes.push({name:e.name,type:"space",before:previousRoom,after:updatedRoom});
      const oldGolf=(old.description.join(" ").match(/\bGolf\s+(\d{1,4}\s*[-–]\s*\d{1,4})\b/i)||[])[1]||"";
      const newGolf=newLabel.find(line=>/^Golf /i.test(line))||"";
      if(oldGolf&&newGolf&&findRange(oldGolf)!==findRange(newGolf))
        changes.push({name:e.name,type:"golf",before:findRange(oldGolf),after:findRange(newGolf)});
    }else changes.push({name:e.name,type:"added",before:"Not on floorplan",after:e.bays});
    for(const area of ranges)planned.push({area,event:e,old,inPlace:Boolean(old&&ref(old.area)===ref(area)),text:desiredText(e,displayLines,old)});
  }
  if(!planned.length&&!lost.length){
    const alignment=new Map();
    for(const block of staff){
      const original=block.cell;
      const style=styles.staff?styles.staff(original.style):styles.center(original.style);
      alignment.set(block.address,relocateOriginalCell(original,block.address,style));
    }
    // Existing event blocks keep their original formatting while receiving
    // centered horizontal and vertical alignment.
    for(const old of original)if(!alignment.has(old.address)){
      alignment.set(old.address,relocateOriginalCell(old.cell,old.address,styles.center(old.cell.style)));
    }
    centerRemainingText(cells,alignment,styles);
    const resultXml=setCell(xml,alignment);
    // Only finish blank sections that were already explicitly prepared in
    // the source. Untouched empty squares must remain individual cells.
    const finalMerges=mergeNodes.slice();
    finalMerges.push(...mergeUnoccupiedSections(finalMerges,cells,alignment,styles,authoredBands));
    const rebuilt=resultXml.replace(/<mergeCells\b([^>]*)>[\s\S]*?<\/mergeCells>/,block=>
      block.replace(/\bcount="\d+"/,'count="'+finalMerges.length+'"')
        .replace(/<mergeCell\b[^>]*\/>/g,"")
        .replace("</mergeCells>",finalMerges.map(m=>'<mergeCell ref="'+ref(m)+'"/>').join("")+"</mergeCells>"));
    return {xml:rebuilt,changes,warnings,placed:0};
  }
  const updates=new Map(),deleted=new Set(),newMerges=mergeNodes.slice();
  const removing=new Set([...lost,...planned.filter(p=>!p.inPlace).map(p=>p.old).filter(Boolean)]);
  function removeMerge(a){const i=newMerges.findIndex(v=>ref(v)===ref(a));if(i>=0)newMerges.splice(i,1)}
  function addMerge(a){if(a.c1!==a.c2||a.r1!==a.r2)newMerges.push(a)}
  function clearArea(area,style,preserveCellBorders=false){
    for(let r=area.r1;r<=area.r2;r++)for(let c=area.c1;c<=area.c2;c++){
      const address=col(c)+r;
      updates.set(address,blankCell(address,styles.clear(preserveCellBorders?(cells.get(address)?.style??style):style)));
    }
  }
  // First clear the old matched blocks. If a staff allocation directly below
  // has identical bay columns, extend that staff merge into the vacated space
  // (Stephen above Kelly is an actual example).
  for(const old of removing){
    removeMerge(old.area);
    clearArea(old.area,old.cell.style,lostSet.has(old));
    const neighbor=staff.find(s=>s.area.c1===old.area.c1&&s.area.c2===old.area.c2&&
      (s.area.r1===old.area.r2+1||s.area.r2+1===old.area.r1)&&
      EVENT_ROWS.some(([a,b])=>Math.min(s.area.r1,old.area.r1)>=a&&Math.max(s.area.r2,old.area.r2)<=b));
    if(neighbor){
      removeMerge(neighbor.area);
      const enlarged={...neighbor.area,r1:Math.min(neighbor.area.r1,old.area.r1),r2:Math.max(neighbor.area.r2,old.area.r2)};
      addMerge(enlarged);
      const top=col(enlarged.c1)+enlarged.r1;
      updates.set(neighbor.address,blankCell(neighbor.address,styles.clear(neighbor.cell.style)));
      updates.set(top,relocateOriginalCell(neighbor.cell,top,styles.staff?styles.staff(neighbor.cell.style):styles.center(neighbor.cell.style)));
      neighbor.area=enlarged;
    }else{
      addMerge(old.area);
    }
  }
  // Merge original staff/blank sections around each new booking. Reposition a
  // displaced staff label within the largest leftover fragment, never discard.
  for(const {area,event,old,text,inPlace} of planned){
    if(!inPlace)for(const existing of newMerges.slice()){
      if(!hit(existing,area))continue;
      const ownedStaff=staff.find(s=>ref(s.area)===ref(existing));
      removeMerge(existing);
      const pieces=subtract(existing,area).filter(x=>x.c1<=x.c2&&x.r1<=x.r2);
      if(ownedStaff&& !pieces.length){warnings.push(event.name+": staff block fully covered");continue}
      for(const piece of pieces)addMerge(piece);
      if(ownedStaff&&pieces.length){
        // Any cut can strand the staffing anchor in a 1-bay sliver even when
        // the new event never covers that anchor (Izack is an example).
        // Move the original styled cell into the best remaining lower area.
        const best=staffFragment(pieces);
        const previous=ownedStaff.address;
        const anchor=col(best.c1)+best.r1;
        if(previous!==anchor){
          updates.set(previous,blankCell(previous,styles.clear(ownedStaff.cell.style)));
        }
        updates.set(anchor,relocateOriginalCell(ownedStaff.cell,anchor,styles.staff?styles.staff(ownedStaff.cell.style):styles.center(ownedStaff.cell.style)));
        // Subsequent events on the same day must recognize the new staff
        // fragment and new text anchor, rather than the pre-split merge.
        ownedStaff.area=best;
        ownedStaff.address=anchor;
      }
    }
    if(!inPlace)addMerge(area);
    for(let r=area.r1;r<=area.r2;r++)for(let c=area.c1;c<=area.c2;c++){
      const address=col(c)+r,sourceStyle=cells.get(address)?.style||old?.cell.style||0;
      const compact=area.r2-area.r1+1===2;
      const edge={
        left:c===area.c1?(c===5?"medium":"light"):null,
        right:c===area.c2?(c===38?"medium":"light"):null,
        top:r===area.r1?([4,9,20,25,36,41].includes(r)?"medium":"light"):null,
        bottom:r===area.r2?([8,13,24,29,40,45].includes(r)?"medium":"light"):null
      };
      const style=(typeof styles.resolve==="function")?
        styles.resolve(sourceStyle,event,compact,inPlace?null:edge):
        styles.event(sourceStyle,event,compact);
      updates.set(address,r===area.r1&&c===area.c1?eventCell(address,text,style):blankCell(address,style));
    }
  }
  // Preserve original staff text and font colors, but keep each name at the
  // bottom of its own section (including tall 12–8 AM/PM allocations).
  for(const allocation of staff){
    const address=col(allocation.area.c1)+allocation.area.r1;
    if(updates.has(address))continue;
    const base=cells.get(address);
    if(!base||!base.text.trim())continue;
    const align=styles.staff?styles.staff(base.style):styles.center(base.style);
    // Only modify the style attribute. Shared strings, rich text, and all
    // other source-cell properties remain byte-for-byte unchanged.
    const original=base.tag;
    updates.set(address,/\bs="\d+"/.test(original)
      ?original.replace(/\bs="\d+"/,'s="'+align+'"')
      :original.replace(/<c\b/,'<c s="'+align+'"'));
  }
  for(const old of original){
    if(updates.has(old.address))continue;
    updates.set(old.address,relocateOriginalCell(old.cell,old.address,styles.center(old.cell.style)));
  }
  centerRemainingText(cells,updates,styles);
  xml=setCell(xml,updates);
  // Do not leave the cancelled booking's clickable link on an empty bay.
  if(lost.length){
    const lostRefs=new Set(lost.flatMap(o=>[o.address,ref(o.area)]));
    xml=xml.replace(/<hyperlinks\b[^>]*>[\s\S]*?<\/hyperlinks>/g,block=>{
      const cleaned=block.replace(/<hyperlink\b[^>]*\/>/g,tag=>
        lostRefs.has((tag.match(/\bref="([^"]+)"/)||[])[1])?"":tag);
      return /<hyperlink\b/.test(cleaned)?cleaned:"";
    });
  }
  // Complete only pre-authored empty sections. Never convert a week of
  // individual blank squares into one giant merged floorplan section.
  newMerges.push(...mergeUnoccupiedSections(newMerges,cells,updates,styles,authoredBands));
  const unique=[...new Map(newMerges.map(m=>[ref(m),m])).values()];
  // Excel cannot safely display overlapping merged cells. Fail the preview
  // and export rather than silently corrupting the uploaded weekly floorplan.
  for(let i=0;i<unique.length;i++){
    const a=unique[i];
    if(a.c1<5||a.c2>38)continue;
    for(let j=i+1;j<unique.length;j++){
      const b=unique[j];
      if(b.c1<5||b.c2>38)continue;
      if(hit(a,b))throw new Error("Overlapping floorplan sections: "+ref(a)+" and "+ref(b));
    }
  }
  xml=xml.replace(/<mergeCells\b([^>]*)>[\s\S]*?<\/mergeCells>/,block=>
    block.replace(/\bcount="\d+"/,'count="'+unique.length+'"')
      .replace(/<mergeCell\b[^>]*\/>/g,"")
      .replace("</mergeCells>",unique.map(m=>'<mergeCell ref="'+ref(m)+'"/>').join("")+"</mergeCells>"));
  return {xml,changes,warnings,placed:planned.length};
}
export function workbookDayPaths(workbookXml){
  const out={};
  for(const tag of workbookXml.match(/<sheet\b[^>]*\/>/g)||[]){
    const name=decode((tag.match(/\bname="([^"]+)"/)||[])[1]||"");
    const d=DAY_NAMES.findIndex(day=>name===day||name.startsWith(day+" "));
    if(d<0||name.startsWith("AM ")||/\bAM$/.test(name))continue;
    if(!(d in out)){
      const index=+(tag.match(/\bsheetId="(\d+)"/)||[])[1];
      if(index)out[d]="xl/worksheets/sheet"+index+".xml";
    }
  }
  return out;
}
export function getLiveEvents(xml,shared){
  const cells=readCellNodes(xml,shared,true);
  const merged=(xml.match(/<mergeCell\b[^>]*ref="([^"]+)"[^>]*\/>/g)||[]).map(x=>areaFromRef((x.match(/\bref="([^"]+)"/)||[])[1]));
  const result=[];
  for(const area of merged){
    const anchor=col(area.c1)+area.r1,cell=cells.get(anchor);
    if(!cell)continue;
    const isFloor=area.c1>=5&&area.c2<=38&&EVENT_ROWS.some(([a,b])=>area.r1>=a&&area.r2<=b);
    if(!isFloor)continue;
    result.push({area,text:cell.text,style:cell.style,isEvent:Boolean(parseExistingEvent(cell.text))});
  }
  return result;
}
export const parseFloorplanCell=readCellNodes;
export const parseFloorplanShared=readShared;
