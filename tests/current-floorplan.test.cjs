const fs=require("node:fs"),vm=require("node:vm"),assert=require("node:assert/strict"),path=require("node:path");
const source=fs.readFileSync(path.join(__dirname,"..","floorplan-sync.js"),"utf8").replace(/^export /gm,"");
const {reconcileDay,workbookDayPaths}=vm.runInNewContext(source+"\n({reconcileDay,workbookDayPaths})",{});
const xml='<worksheet><sheetData>'+
'<row r="9"><c r="Q9" s="2" t="inlineStr"><is><t>Bryce S SL 5\nHH04</t></is></c><c r="AB9" s="2" t="inlineStr"><is><t>Other employee</t></is></c></row>'+
'<row r="25"><c r="O25" s="3" t="inlineStr"><is><t>Stephen&#39;s Surprise Birthday Party\nSig S 630-9\n25ppl\nUlt Bites\nEA Bar- Nick T 5</t></is></c></row>'+
'<row r="28"><c r="O28" s="2" t="inlineStr"><is><t>Kelly G 5 SL\n*online learning*\nHH11</t></is></c></row>'+
'</sheetData><mergeCells count="3"><mergeCell ref="O25:S27"/><mergeCell ref="O28:S29"/><mergeCell ref="Q9:X13"/></mergeCells></worksheet>';
const styles={clear:()=>1,event:()=>3,center:()=>2};
const display=e=>[e.name,"6:30-9",e.guests+"ppl",e.package];
const updated={id:"stephen",name:"Stephen's Surprise Birthday Party",bays:"313-316",start:"18:30",end:"21:00",guests:40,package:"Ultimate",category:"Buffet",status:"Definite"};
const x=reconcileDay(xml,[],[updated],styles,display);
function cell(s,ref){const re=new RegExp('<c\\b(?=[^>]*\\br="'+ref+'")[^>]*>[\\s\\S]*?<\\/c>');return (s.match(re)||[])[0]||""}
function merges(s){return [...s.matchAll(/<mergeCell\b[^>]*ref="([^"]+)"/g)].map(x=>x[1])}
assert.equal(x.placed,1,JSON.stringify(x.warnings));
assert(x.changes.some(x=>x.type==="guests"&&x.before==="25ppl"&&x.after==="40ppl"));
assert(x.changes.some(x=>x.type==="bays"&&x.before==="211-215"&&x.after==="313-316"));
assert(cell(x.xml,"Q9").includes("Stephen"),"Stephen should be moved to Bryce's section");
assert(cell(x.xml,"Q9").includes("Nick T 5"),"Attached event staffing note should move with Stephen");
assert(cell(x.xml,"O25").includes("Kelly"),"Kelly should expand into Stephen's old section");
assert(!cell(x.xml,"O28").includes("Kelly"),"Kelly's old cell must not retain duplicate text");
assert(cell(x.xml,"Q12").includes("Bryce"),"Bryce staffing must survive event placement");
assert(cell(x.xml,"AB9").includes("Other employee"),"Unrelated staffing was overwritten");
assert(merges(x.xml).includes("O25:S29"),"Stephen's vacated area did not merge with Kelly");
assert(merges(x.xml).includes("Q9:T11"),"New Stephen bay assignment not merged");
assert(merges(x.xml).includes("Q12:X13"),"Bryce's remaining staffing area not merged");
assert(!merges(x.xml).includes("O25:S27"),"Old event merge was not removed");
const same={...updated,bays:"211-215",guests:40};
const y=reconcileDay(xml,[],[same],styles,display);
assert.equal(y.placed,1);
assert(merges(y.xml).includes("O25:S27"),"In-place update removed original merge");
assert(merges(y.xml).includes("O28:S29"),"In-place update should retain Kelly's original merge");
assert(cell(y.xml,"O25").includes("40ppl"),"In-place guest update failed");
assert(cell(y.xml,"O28").includes("Kelly"),"In-place update modified Kelly");
assert.equal(workbookDayPaths('<sheets><sheet name="Monday 10.12" sheetId="1"/><sheet name="AM Monday 10.12" sheetId="2"/><sheet name="Tuesday 10.13" sheetId="3"/><sheet name="Tuesday 10.13 AM" sheetId="4"/><sheet name="Wednesday 10.14" sheetId="5"/><sheet name="Thursday 10.15" sheetId="7"/><sheet name="Friday 10.16" sheetId="9"/><sheet name="Saturday 10.17" sheetId="11"/><sheet name="Sunday 10.18" sheetId="12"/></sheets>')[4],"xl/worksheets/sheet9.xml");

// Existing-floorplan readers must recognize every new label so updates can
// preserve the event block and report a changed buffet correctly.
const originalParser=vm.runInNewContext(source+"\nparseExistingEvent",{},{timeout:5000});
for(const label of ["Taste of TG","Cantina","Festive Fare","Chefs Table","Modern Med","Rise & Shine","Continental","Cantina + Festive Fare"]){
  const previous=originalParser("Sample Buffet\n5-7\n30ppl\n"+label);
  assert.equal(previous.package,label,"Unrecognized pre-existing package "+label);
}

// Oversized custom event blocks in an uploaded floorplan are deliberate.
// Preserve them ONLY while their bays and AM/PM section remain unchanged;
// new/moved events still use the regular 3-row layout.
const pentairMaster='<worksheet><sheetData><row r="25"><c r="E25" s="19" t="inlineStr"><is><t>'+
  'Pentair&#10;Sig N 6-9&#10;40ppl&#10;Smokehouse&#10;EAO- Eduardo C</t></is></c></row>'+
  '</sheetData><mergeCells count="1"><mergeCell ref="E25:G29"/></mergeCells></worksheet>';
const pentair={name:"Pentair",bays:"201-203",start:"18:00",end:"21:00",
  guests:45,package:"Smokehouse",category:"Buffet",status:"Definite"};
const retained=reconcileDay(pentairMaster,[],[pentair],styles,display);
assert.equal(retained.placed,1,"Existing custom-height booking should be plotted");
assert(merges(retained.xml).includes("E25:G29"),"Original five-row Pentair event was incorrectly shrunk");
assert(!merges(retained.xml).includes("E25:G27"),"Existing oversized event was replaced by default 3 rows");
assert(cell(retained.xml,"E25").includes("45ppl"),"Existing full-height event details were not updated");
assert(cell(retained.xml,"E25").includes("Eduardo C"),"Existing event note was lost");
const movedTall=reconcileDay(pentairMaster,[],[{...pentair,bays:"204-206"}],styles,display);
assert(merges(movedTall.xml).includes("H25:J27"),"Moved event incorrectly retained 5-row custom height");
assert(!merges(movedTall.xml).includes("H25:J29"),"Custom height should not follow a bay move");
const changedShift=reconcileDay(pentairMaster,[],[{...pentair,start:"12:00",end:"15:00"}],styles,display);
assert(merges(changedShift.xml).includes("E20:G22"),"AM shift change should create standard 3-high event");
assert(!merges(changedShift.xml).includes("E25:G29"),"Vacated unstaffed event space should return to individual cells");
const newStandard=reconcileDay('<worksheet><sheetData><row r="25"><c r="E25" s="2"/></row></sheetData><mergeCells count="0"></mergeCells></worksheet>',
  [],[pentair],styles,display);
assert(merges(newStandard.xml).includes("E25:G27"),"A new event should remain standard 3 rows");
assert(!merges(newStandard.xml).includes("E25:G29"),"Never invent 5-row event blocks");
const stellantisMaster=pentairMaster.replace(/Pentair/g,"Stellantis").replace(/E25:G29/g,"E25:G28");
const stellantis=reconcileDay(stellantisMaster,[],[{...pentair,name:"Stellantis"}],styles,display);
assert(merges(stellantis.xml).includes("E25:G28"),"Original four-row booking must retain its shape");
const stackedMaster=pentairMaster.replace(/E25:G29/g,"E25:G26");
const stacked=reconcileDay(stackedMaster,[],[pentair],styles,display);
assert(merges(stacked.xml).includes("E25:G26"),"Existing two-row stacked booking must stay two rows");
const stackedMoved=reconcileDay(stackedMaster,[],[{...pentair,bays:"204-206"}],styles,display);
assert(merges(stackedMoved.xml).includes("H25:J26"),"Two-row stacked booking moved bays should retain two-high handling");

// Mid-shift employee sections span all ten AM/PM rows. They must remain
// continuous until an event actually needs the space, then split without
// losing the original staff shared string or font assignment.
const tall='<worksheet><sheetData><row r="36">'+
  '<c r="E36" s="62" t="s"><v>0</v></c>'+
  '<c r="M36" s="91" t="s"><v>1</v></c></row>'+
  '</sheetData><mergeCells count="2"><mergeCell ref="E36:L45"/><mergeCell ref="M36:T45"/></mergeCells></worksheet>';
const richStyles={...styles,staff:()=>417};
const longEvent={name:"New Midday Booking",bays:"101-103",start:"12:00",end:"15:00",guests:20,package:"Fajita",category:"Buffet",status:"Definite"};
const shifted=reconcileDay(tall,["Aidan R DBL\nw/ Erick P","Violet B 12-8"],[longEvent],richStyles,display);
assert.equal(shifted.placed,1,"Midday event should fit inside tall first-floor staff allocation");
assert(merges(shifted.xml).includes("E39:L45"),"Remaining staffed merge must span the AM/PM divide");
assert(merges(shifted.xml).includes("H36:L38"),"The adjacent upper staff section must remain merged: "+JSON.stringify(merges(shifted.xml)));
assert(merges(shifted.xml).includes("M36:T45"),"Unaffected 12–8 section must stay ten rows tall");
assert(cell(shifted.xml,"E39").includes('t="s"><v>0</v>'),"Moved staff label lost its original rich/shared-string reference");
assert(cell(shifted.xml,"E39").includes('s="417"'),"Moved staff label did not retain its source style and bottom alignment");
assert(cell(shifted.xml,"M36").includes('t="s"><v>1</v>'),"Unrelated mid-shift staff label was changed");
const keepLong=reconcileDay(tall,["Aidan R DBL\nw/ Erick P","Violet B 12-8"],[],richStyles,display);
assert(merges(keepLong.xml).includes("E36:L45")&&merges(keepLong.xml).includes("M36:T45"),"Unchanged tall staffing merges were modified");
assert(cell(keepLong.xml,"E36").includes('t="s"><v>0</v>'),"Unchanged 12–8 staff text was rewritten");
// When an inserted event splits a staffing section without covering its
// top-left cell, staff still belongs in the broad lower section, not a
// one/two-bay strip on the left (Izack example).
const skinny='<worksheet><sheetData><row r="20"><c r="O20" s="22" t="inlineStr"><is><t>Izack P 930</t></is></c></row></sheetData>'+
  '<mergeCells count="1"><mergeCell ref="O20:W24"/></mergeCells></worksheet>';
const izackEvent={name:"Joey Birthday",bays:"213-217",start:"10:00",end:"12:00",guests:19,package:"Flex",category:"Flex",status:"Definite"};
const relocated=reconcileDay(skinny,[],[izackEvent],richStyles,display);
assert.equal(relocated.placed,1,JSON.stringify(relocated.warnings));
assert(merges(relocated.xml).includes("O23:W24"),"Broad lower staff merge disappeared");
assert(merges(relocated.xml).includes("O20:P22"),"Unoccupied side strip should remain");
assert(cell(relocated.xml,"O23").includes("Izack P 930"),"Staff name should move to the bottom section");
assert(!cell(relocated.xml,"O20").includes("Izack P 930"),"Staff name still stranded in the narrow strip");

// Current Floorplan uploads can have individual empty bay squares with
// events/staff already present, but NO pre-built blank staffing sections.
// Do not manufacture large merged areas in those otherwise untouched cells.
const emptyGrid='<worksheet><sheetData><row r="4"><c r="E4" s="1"/><c r="F4" s="1"/><c r="G4" s="1"/></row>'+
  '<row r="5"><c r="E5" s="1"/><c r="F5" s="1"/><c r="G5" s="1"/></row>'+
  '</sheetData><mergeCells count="0"></mergeCells></worksheet>';
const unsectioned=reconcileDay(emptyGrid,[],[],styles,display);
assert.deepEqual(merges(unsectioned.xml),[],"Unsectioned uploaded floorplan merged blank squares");
assert(/<c\s+r="E4"\s+s="1"\s*\/>/.test(unsectioned.xml),"Empty source bay cell disappeared");
const existingEvent='<worksheet><sheetData><row r="9"><c r="O9" s="2" t="inlineStr"><is>'+
  '<t>Prior Event&#10;5-7&#10;10ppl&#10;Flex</t></is></c></row></sheetData>'+
  '<mergeCells count="1"><mergeCell ref="O9:P11"/></mergeCells></worksheet>';
const preserved=reconcileDay(existingEvent,[],[],styles,display);
assert.deepEqual(merges(preserved.xml),["O9:P11"],"Existing events caused unrelated empty bays to merge");
const newBooking={name:"New Event",bays:"301-302",start:"11:00",end:"13:00",
  guests:12,package:"Flex",category:"Flex",status:"Definite"};
const withNewBooking=reconcileDay(existingEvent,[],[newBooking],styles,display);
assert(merges(withNewBooking.xml).includes("E4:F6"),"New booking wasn't merged to its required event block");
assert(merges(withNewBooking.xml).includes("O9:P11"),"Unchanged existing event merge was altered");
assert.equal(merges(withNewBooking.xml).length,2,"Added booking merged unrelated empty squares");

// An existing blank section is not permission to merge other grid cells
// in that same AM/PM band, even when the source contains a few such merges.
const authored=emptyGrid.replace('<mergeCells count="0"></mergeCells>',
  '<mergeCells count="2"><mergeCell ref="H4:AL8"/><mergeCell ref="H9:AL13"/></mergeCells>');
const filled=reconcileDay(authored,[],[],styles,display);
assert.deepEqual(merges(filled.xml),["H4:AL8","H9:AL13"],"Existing clear sections must be preserved without extending into the grid");
const labeled=authored.replace('<c r="F4" s="1"/>',
  '<c r="F4" s="1" t="inlineStr"><is><t>Staff One</t></is></c>');
const untouched=reconcileDay(labeled,[],[],styles,display);
assert(cell(untouched.xml,"F4").includes("Staff One"),"Employee label was lost");
assert.deepEqual(merges(untouched.xml),["H4:AL8","H9:AL13"]);
const partialSections=emptyGrid.replace('<mergeCells count="0"></mergeCells>',
  '<mergeCells count="1"><mergeCell ref="K7:L8"/></mergeCells>');
const gridBooking={...updated,name:"Grid Booking",bays:"307-309",start:"13:00",end:"15:00"};
const plottedGrid=reconcileDay(partialSections,[],[gridBooking],styles,display);
assert.deepEqual(merges(plottedGrid.xml).sort(),["K4:M6","K7:L8"],"A single small blank merge must not trigger giant unrelated merges");
const movedGrid=reconcileDay(plottedGrid.xml,[],[{...gridBooking,bays:"313-314"}],styles,display);
assert.deepEqual(merges(movedGrid.xml).sort(),["K7:L8","Q4:R6"],"Moving a booking must not create a blank event merge");
const clearedGrid=reconcileDay(plottedGrid.xml,[],[{...gridBooking,status:"Lost"}],{...styles,bookingStatus:()=> "Tentative"},display);
assert.deepEqual(merges(clearedGrid.xml),["K7:L8"],"Lost event must restore grid without changing an existing clear section");
assert(!clearedGrid.xml.includes("Grid Booking"));

// Real uploaded weekly masters have about 76,000 styled cells per day, most
// outside the floorplan. Reconciliation must not process them as event cells.
const colRef=n=>{let x=n,out="";while(x){x--;out=String.fromCharCode(65+x%26)+out;x=Math.floor(x/26)}return out};
const denseRows=Array.from({length:8},(_,i)=>{
  const row=100+i;
  return '<row r="'+row+'">'+Array.from({length:10000},(_,c)=>
    '<c r="'+colRef(c+1)+row+'" s="1"/>').join("")+'</row>';
}).join("");
const denseXml='<worksheet><sheetData><row r="4"><c r="E4" s="1"/></row>'+denseRows+
  '</sheetData><mergeCells count="0"></mergeCells></worksheet>';
const benchmarkStart=Date.now();
const denseResult=reconcileDay(denseXml,[],[],styles,display);
const benchmarkTime=Date.now()-benchmarkStart;
assert(denseResult.xml.includes('<row r="107">'),"Unrelated worksheet data got removed");
assert(benchmarkTime<30000,"Dense 80,000-cell source took "+benchmarkTime+" ms");
console.log("PASS: 80k-cell floorplan reconciliation in "+benchmarkTime+" ms");
console.log("PASS: moved birthday expands Kelly, preserves Bryce, in-place updates retain staffing, custom 16-sheet workbook selects real weekdays");


// Status changes are derived from the original fill, not from event text.
const statusStyles={...styles,bookingStatus:s=>s===9?"Tentative":s===3?"Definite":"",resolve:(_s,e)=>e.status==="Definite"?3:9};
const statusMaster='<worksheet><sheetData><row r="25">'+
  '<c r="E25" s="9" t="inlineStr"><is><t>Sample Party\n7-10\n30ppl\nTaste of TG</t></is></c>'+
  '<c r="K25" s="3" t="inlineStr"><is><t>Confirmed Party\n7-10\n14ppl\nPleaser</t></is></c>'+
  '</row><row r="28"><c r="E28" s="2" t="inlineStr"><is><t>Staff Member 5</t></is></c></row></sheetData>'+
  '<mergeCells count="3"><mergeCell ref="E25:I27"/><mergeCell ref="K25:L27"/><mergeCell ref="E28:I29"/></mergeCells>'+
  '<hyperlinks><hyperlink ref="E25" r:id="rId1"/><hyperlink ref="K25" r:id="rId2"/></hyperlinks></worksheet>';
const statusEvent={name:"Sample Party",bays:"201-205",start:"19:00",end:"22:00",guests:30,package:"Taste of TG",category:"Buffet",status:"Definite"};
const confirmStatus=reconcileDay(statusMaster,[],[statusEvent],statusStyles,e=>[e.name,"7-10",e.guests+"ppl",e.package]);
assert(confirmStatus.changes.some(c=>c.type==="status"&&c.before==="Tentative"&&c.after==="Definite"));
assert(cell(confirmStatus.xml,"E25").includes('s="3"'));
assert(merges(confirmStatus.xml).includes("E25:I27"));
const stillTentative=reconcileDay(statusMaster,[],[{...statusEvent,status:"Tentative"}],statusStyles,display);
assert(!stillTentative.changes.some(c=>c.type==="status"));
assert(cell(stillTentative.xml,"E25").includes('s="9"'));
const cancelled=reconcileDay(statusMaster,[],[{...statusEvent,status:"Lost",bays:""}],statusStyles,display);
assert(cancelled.changes.some(c=>c.before==="Tentative"&&c.after==="Lost"));
assert(!cancelled.xml.includes("Sample Party"));
assert(cancelled.xml.includes("Confirmed Party")&&cancelled.xml.includes("Staff Member 5"));
assert(!cancelled.xml.includes('hyperlink ref="E25"')&&cancelled.xml.includes('hyperlink ref="K25"'));
assert.equal(cancelled.placed,0);
const disappeared=reconcileDay(statusMaster,[],[],statusStyles,display,{missingIsLost:true,reportNames:[]});
assert(disappeared.changes.some(c=>c.after==="Lost"));
assert(!disappeared.xml.includes("Sample Party")&&disappeared.xml.includes("Confirmed Party"));
const menuProtected=reconcileDay(statusMaster,[],[],statusStyles,display,{missingIsLost:true,reportNames:["Sample Party"]});
assert(menuProtected.xml.includes("Sample Party"));
const uncovered=reconcileDay(statusMaster,[],[],statusStyles,display);
assert(uncovered.xml.includes("Sample Party"));
assert(!reconcileDay(statusMaster,[],[{...statusEvent,name:"Unknown Lost",status:"Lost"}],statusStyles,display).xml.includes("Unknown Lost"));

// Exercise the real XLSX style lookup with all five package palettes,
// the manually selected blue from Excel, and a theme-based fill.
const exportSource=fs.readFileSync(path.join(__dirname,"..","excel-export.js"),"utf8");
const colorHelpers=exportSource.slice(exportSource.indexOf("const COLORS="),exportSource.indexOf("function colName("));
const styleTools=vm.runInNewContext(colorHelpers+"\n({bookingFillStatus,existingFillRgb,themePalette,recolorStyles,COLORS})",{});
for(const [light,dark] of Object.values(styleTools.COLORS)){
  assert.equal(styleTools.bookingFillStatus(light),"Definite");
  assert.equal(styleTools.bookingFillStatus(dark),"Tentative");
}
assert.equal(styleTools.bookingFillStatus("4D76D6"),"Tentative");
assert.equal(styleTools.bookingFillStatus("FFFFFF"),"");
const theme='<a:clrScheme><a:accent1><a:srgbClr val="4472C4"/></a:accent1></a:clrScheme>';
assert.equal(styleTools.existingFillRgb('<fill><patternFill patternType="solid"><fgColor theme="4"/></patternFill></fill>',styleTools.themePalette(theme)),"4472C4");
const testStyles='<styleSheet><fonts count="1"><font/></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="solid"><fgColor theme="4"/></patternFill></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf fillId="0"/><xf fillId="1"/></cellXfs></styleSheet>';
assert.equal(styleTools.recolorStyles(testStyles,theme).styleIds.bookingStatus(1),"Tentative");
console.log("PASS — tentative booking status transitions, lost-only updates, fill detection, report coverage and protected staffing.");


// Current-floorplan regression: an existing 3-row AM event must shrink
// when the latest reports add a later booking on the same pair of bays.
const logan={name:"Early Party",bays:"219-220",start:"10:30",end:"12:30",guests:7,package:"Flex",category:"Flex",status:"Definite"};
const zoey={name:"Later Party",bays:"219-220",start:"15:30",end:"17:30",guests:7,package:"Youth",category:"Youth",status:"Definite"};
const stackDisplay=e=>[e.name,e.start+"-"+e.end,e.guests+"ppl",e.package];
const stackSource='<worksheet><sheetData>'+
  '<row r="20"><c r="W20" s="3" t="inlineStr"><is><t>Early Party&#10;1030-1230&#10;7ppl&#10;Flex&#10;EAO- Sample Host</t></is></c></row>'+
  '<row r="23"><c r="S23" s="2" t="inlineStr"><is><t>Staff Allocation</t></is></c></row>'+
  '</sheetData><mergeCells count="2"><mergeCell ref="W20:X22"/><mergeCell ref="S23:AD24"/></mergeCells></worksheet>';
const orderedStackResult=reconcileDay(stackSource,[],[logan,zoey],styles,stackDisplay);
assert.equal(orderedStackResult.placed,2,JSON.stringify(orderedStackResult.warnings));
const stackResult=reconcileDay(stackSource,[],[zoey,logan],styles,stackDisplay);
assert.equal(stackResult.placed,2,JSON.stringify(stackResult.warnings));
assert.equal(stackResult.warnings.length,0);
assert(merges(stackResult.xml).includes("W20:X21"),"Earlier event must be 2 rows high");
assert(merges(stackResult.xml).includes("W22:X23"),"Later event must occupy the next 2 rows");
assert(!merges(stackResult.xml).includes("W20:X22"),"Original three-row event merge was not removed");
assert(cell(stackResult.xml,"W20").includes("Early Party")&&cell(stackResult.xml,"W20").includes("Sample Host"));
assert(cell(stackResult.xml,"W22").includes("Later Party"));
assert.equal((stackResult.xml.match(/Staff Allocation/g)||[]).length,1,"Staff allocation should survive exactly once");
assert(stackResult.changes.some(c=>c.name==="Later Party"&&c.type==="added"));
const stackAgain=reconcileDay(stackResult.xml,[],[logan,zoey],styles,stackDisplay);
assert.equal(stackAgain.placed,2);
assert.equal(stackAgain.warnings.length,0);
assert(merges(stackAgain.xml).includes("W20:X21")&&merges(stackAgain.xml).includes("W22:X23"));
assert.equal((stackAgain.xml.match(/Staff Allocation/g)||[]).length,1);
// Both-new and partially shared bay ranges must follow the same rules.
const blankStack=reconcileDay(emptyGrid,[],[zoey,logan],styles,stackDisplay);
assert.equal(blankStack.placed,2);
assert.deepEqual(merges(blankStack.xml).sort(),["W20:X21","W22:X23"]);
const partialStack=reconcileDay(emptyGrid,[],[logan,{...zoey,bays:"220-222"}],styles,stackDisplay);
assert.equal(partialStack.placed,2);
assert.deepEqual(merges(partialStack.xml).sort(),["W20:X21","X22:Z23"]);
const separatePeriods=reconcileDay(emptyGrid,[],[logan,{...zoey,start:"16:00",end:"18:00"}],styles,stackDisplay);
assert.deepEqual(merges(separatePeriods.xml).sort(),["W20:X22","W25:X27"]);
const lostPartner=reconcileDay(stackSource,[],[logan,{...zoey,status:"Lost"}],styles,stackDisplay);
assert(merges(lostPartner.xml).includes("W20:X22"),"Lost bookings must not cause a compact stack");
// Existing later booking moves below an earlier new booking rather than
// keeping its old three-row anchor and excluding the new booking.
const laterSource=stackSource.replace(/Early Party/g,"Later Party").replace(/1030-1230/g,"330-530")
  .replace("</worksheet>",'<hyperlinks><hyperlink ref="W20" r:id="rId9"/></hyperlinks></worksheet>');
const reversedStack=reconcileDay(laterSource,[],[zoey,logan],styles,stackDisplay);
assert.equal(reversedStack.placed,2,JSON.stringify(reversedStack.warnings));
assert(cell(reversedStack.xml,"W20").includes("Early Party"));
assert(cell(reversedStack.xml,"W22").includes("Later Party")&&cell(reversedStack.xml,"W22").includes("Sample Host"));
assert(reversedStack.xml.includes('<hyperlink ref="W22" r:id="rId9"/>'),"Original later booking hyperlink should move with its anchor");
assert(!reversedStack.xml.includes('<hyperlink ref="W20" r:id="rId9"/>'));
// Preserve an unreported existing booking instead of overwriting it.
const protectedStack=reconcileDay(stackSource,[],[zoey],styles,stackDisplay);
assert.equal(protectedStack.placed,0);
assert(protectedStack.warnings.length&&cell(protectedStack.xml,"W20").includes("Early Party"));
console.log("PASS: current floorplan stacks existing/new and two new bookings, partial overlap, chronological order, staffing, period isolation, and lost status.");
