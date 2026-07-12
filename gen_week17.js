const pptxgen = require("pptxgenjs");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "ITC 12";
p.title = "Computer Programming 1 - Weeks 17-18";

const DARK = "04293A", TEAL = "046E8F", SEA = "0F9D9D", AMBER = "F4A81D";
const INK = "1F3540", MUTE = "6A7C84", WHITE = "FFFFFF";
const CARD = "F2F8F9", LINEC = "D8E6EA", CODEBG = "062A3A", RED = "C0392B", REDBG = "FBEEEC", REDINK = "92392B", GREEN = "1E7B4F";
const HEAD = "Cambria", BODY = "Calibri", MONO = "Courier New";
const WK = "W17";
const FOOT = "ITC 12 · Computer Programming 1 · Weeks 17–18";

let n = 0;
function slide(dark) {
  n++;
  const s = p.addSlide();
  s.background = { color: dark ? DARK : WHITE };
  if (!dark) {
    s.addText(FOOT, { x:0.5, y:7.08, w:8.5, h:0.3, fontFace:BODY, fontSize:9, color:MUTE });
    s.addText(String(n), { x:12.5, y:7.08, w:0.4, h:0.3, fontFace:BODY, fontSize:9, color:MUTE, align:"right" });
  }
  return s;
}
function header(s, title) {
  s.addText(title, { x:0.55, y:0.32, w:10.6, h:0.95, fontFace:HEAD, fontSize:29, bold:true, color:TEAL, valign:"middle" });
  s.addShape("ellipse", { x:12.05, y:0.45, w:0.85, h:0.75, fill:{color:SEA} });
  s.addText(WK, { x:12.05, y:0.45, w:0.85, h:0.75, align:"center", valign:"middle", fontSize:13, bold:true, color:WHITE, fontFace:BODY });
}
function card(s, x, y, w, h, fill) {
  s.addShape("roundRect", { x, y, w, h, rectRadius:0.09,
    fill:{color: fill||CARD}, line:{color:LINEC, width:1},
    shadow:{ type:"outer", color:"B9CBD1", blur:7, offset:3, angle:90, opacity:0.3 } });
}
function badge(s, x, y, d, color, txt, tcolor) {
  s.addShape("ellipse", { x, y, w:d, h:d, fill:{color} });
  s.addText(txt, { x, y, w:d, h:d, align:"center", valign:"middle", fontSize: d>0.8?18:13, bold:true, color:tcolor||WHITE, fontFace:BODY });
}
function code(s, x, y, w, h, lines) {
  s.addShape("roundRect", { x, y, w, h, rectRadius:0.06, fill:{color:CODEBG} });
  s.addText(lines, { x:x+0.25, y:y+0.15, w:w-0.5, h:h-0.3, fontFace:MONO, fontSize:15, color:"E8F4F6", valign:"top", align:"left", lineSpacingMultiple:1.05 });
}
function divider(title, part, sub) {
  const s = slide(true);
  badge(s, 0.7, 2.55, 1.0, AMBER, part, DARK);
  s.addText(title, { x:1.95, y:2.55, w:10.5, h:1.1, fontFace:HEAD, fontSize:36, bold:true, color:WHITE, valign:"middle" });
  if (sub) s.addText(sub, { x:1.97, y:3.7, w:10.5, h:0.6, fontFace:BODY, fontSize:16, italic:true, color:"9FD9DD" });
  return s;
}
function bullets(items, opts) {
  return items.map((t,i)=>({ text:t, options:Object.assign({ bullet:{indent:14}, breakLine:true, paraSpaceAfter:8, fontFace:BODY, fontSize:16, color:INK }, opts||{}, i===items.length-1?{breakLine:false}:{}) }));
}
// standard container slide + returns slide for addNotes
function containerSlide(headerTitle, hdr, analogy, incl, codeLines, useWhen) {
  const s = slide();
  header(s, headerTitle);
  card(s,0.6,1.6,12.15,0.9,CARD);
  s.addText([
    {text:hdr+"  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:analogy,options:{color:INK,fontSize:16}},
  ],{x:1.0,y:1.6,w:11.4,h:0.9,fontFace:BODY,valign:"middle"});
  code(s,0.6,2.75,7.4,3.0,codeLines);
  card(s,8.15,2.75,4.6,3.0,WHITE);
  s.addText("Use it when…",{x:8.45,y:2.95,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText(bullets(useWhen,{fontSize:14.5,color:INK}),{x:8.45,y:3.45,w:4.1,h:2.2,valign:"top"});
  s.addText("Add  "+incl+"  at the top of your program.",{x:0.6,y:5.9,w:12,h:0.4,fontFace:BODY,fontSize:13,italic:true,color:MUTE});
  return s;
}

/* ---------------- 1 — TITLE ---------------- */
{
  const s = slide(true);
  s.addText("COMPUTER PROGRAMMING 1", { x:0.8, y:1.4, w:11.7, h:0.6, fontFace:BODY, fontSize:18, color:SEA, charSpacing:3 });
  s.addText("Intro to STL & Data Structures", { x:0.8, y:1.95, w:12.0, h:1.3, fontFace:HEAD, fontSize:40, bold:true, color:WHITE });
  s.addText("Weeks 17–18 — Ready-made tools for storing and organizing data",
    { x:0.82, y:3.35, w:11.7, h:0.6, fontFace:BODY, fontSize:18, italic:true, color:"CFE9EC" });
  badge(s, 0.85, 4.55, 0.55, AMBER, "17", DARK);
  s.addText("Don't rebuild lists and searches by hand — C++ already gives them to you.",
    { x:1.55, y:4.55, w:10.8, h:0.55, fontFace:BODY, fontSize:15, color:"9FD9DD", valign:"middle" });
  s.addText("Southland College · School of Engineering, Computer Studies and Architecture",
    { x:0.82, y:6.6, w:11.7, h:0.4, fontFace:BODY, fontSize:12, color:"7FB6BC" });
  s.addNotes("INSTRUCTOR NOTE (cohort): Our final topic, spread over two sessions. Goal (CLO 3) is to IDENTIFY what each STL container is for — not master them. Keep every example tiny and lean on real-world analogies (plates, lines, dictionaries). vector is the one they'll actually use; the rest are 'know what it's for'. Open with the growing-class-list idea from last week.");
}

/* ---------------- 2 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Where We Are Now");
  const items=[
    ["Arrays","many values, but a FIXED size"],
    ["Loops","walk through a collection"],
    ["Structs / Classes","model your own data"],
    ["OOP","objects: data + actions"],
  ];
  const cols=2, cw=5.9, ch=1.35, x0=0.6, y0=1.7, gx=0.35, gy=0.3;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.3,cy+0.35,0.6,SEA,"✓");
    s.addText(it[0],{x:cx+1.05,y:cy+0.18,w:cw-1.2,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:INK});
    s.addText(it[1],{x:cx+1.05,y:cy+0.68,w:cw-1.2,h:0.55,fontFace:BODY,fontSize:13,color:MUTE});
  });
  card(s,0.6,4.95,12.15,1.4,CARD);
  badge(s,0.95,5.25,0.7,AMBER,"?",DARK);
  s.addText([
    {text:"Warm-up:  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"A class list grows as students enroll and shrinks as they drop. An array can't resize. What if a container could grow and shrink on its own?",options:{color:INK,fontSize:16}},
  ],{x:1.85,y:4.95,w:10.6,h:1.4,fontFace:BODY,valign:"middle"});
  s.addNotes("Recall the tools so far. The warm-up exposes the array's big limit — fixed size. The STL's vector fixes exactly that, and the STL offers many more ready-made containers. That's today.");
}

/* ---------------- 3 — OBJECTIVES ---------------- */
{
  const s = slide();
  header(s, "Learning Objectives (Two Sessions)");
  card(s,0.6,1.7,7.7,4.9,WHITE);
  s.addText("By the end of these meetings, you will be able to:", {x:0.95,y:1.95,w:7,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  const objs=[
    "Explain what the STL is and why it saves work.",
    "Use a vector — a growable array.",
    "Identify the purpose of list, deque, stack, queue, set, and map.",
    "Explain what iterators and algorithms are for.",
    "Identify the right container for a given problem.",
  ];
  s.addText(bullets(objs,{fontSize:15,color:INK,paraSpaceAfter:11}), {x:0.95,y:2.5,w:7,h:3.9,valign:"top"});
  card(s,8.6,1.7,4.2,4.9,CARD);
  s.addText("Curriculum Alignment",{x:8.9,y:1.95,w:3.6,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  badge(s,8.9,2.55,0.7,AMBER,"CLO 3",DARK);
  s.addText([
    {text:"CLO 3\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Identify the inputs, processes, outputs, and appropriate C++ constructs to solve basic problems.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:9.75,y:2.5,w:2.85,h:1.6,valign:"top",fontFace:BODY});
  s.addText([
    {text:"Weeks 17–18 ILO\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Identify the purpose and basic applications of STL containers, iterators, and algorithms.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:8.9,y:4.35,w:3.7,h:2.0,valign:"top",fontFace:BODY});
  s.addNotes("CLO 3 — 'Identify the purpose'. Objective 5 is the heart: matching a container to a problem. Only vector needs hands-on fluency; the rest are recognition. Two sessions give room to breathe.");
}

/* ---------------- NEW — WHAT IS A DATA STRUCTURE ---------------- */
{
  const s = slide();
  header(s, "What is a Data Structure?");
  card(s,0.6,1.8,6.0,4.5,WHITE);
  s.addText("A data structure is a way of ORGANIZING data so a program can use it efficiently.",
    {x:0.95,y:2.1,w:5.3,h:1.5,fontFace:BODY,fontSize:18,color:INK,valign:"top"});
  s.addText("Different shapes suit different jobs — some keep order, some stay unique, some let you look things up fast.",
    {x:0.95,y:3.6,w:5.3,h:1.6,fontFace:BODY,fontSize:16,color:MUTE,valign:"top"});
  card(s,6.95,1.8,5.8,4.5,CARD);
  s.addText("Analogy: real-life storage",{x:7.3,y:2.05,w:5,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  s.addText("A bookshelf keeps order. A stack of plates is last-on, first-off. A line is first-come, first-served. A dictionary looks up meanings. Each ORGANIZES things a different way, for a different need.",
    {x:7.3,y:2.65,w:5.1,h:2.6,fontFace:BODY,fontSize:15,color:MUTE,valign:"top"});
  s.addNotes("The 'DS' in the topic. A data structure = a way to organize data for a job. Real life is full of them: shelves, plate stacks, lines, dictionaries. The STL gives ready-made versions of these shapes. Set this up before the STL so the containers feel like familiar objects.");
}

/* ---------------- 4 — WHAT IS STL ---------------- */
{
  const s = slide();
  header(s, "What is the STL?");
  card(s,0.6,1.8,6.0,4.5,WHITE);
  s.addText("The STL (Standard Template Library) is a toolbox built into C++ — ready-made containers and tools for handling data.",
    {x:0.95,y:2.1,w:5.3,h:1.8,fontFace:BODY,fontSize:18,color:INK,valign:"top"});
  s.addText("You get growable lists, searching, and sorting — without writing them yourself.",
    {x:0.95,y:3.95,w:5.3,h:1.3,fontFace:BODY,fontSize:16,color:MUTE,valign:"top"});
  card(s,6.95,1.8,5.8,4.5,CARD);
  s.addText("Analogy: a kitchen with appliances",{x:7.3,y:2.05,w:5.3,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  s.addText("You could whisk eggs by hand for an hour — or use the mixer that's already there. The STL is the set of appliances: proven tools, ready to use, so you focus on the recipe, not the tools.",
    {x:7.3,y:2.7,w:5.1,h:2.6,fontFace:BODY,fontSize:15,color:MUTE,valign:"top"});
  s.addNotes("STL = a built-in toolbox of containers + algorithms. Big idea: don't reinvent the wheel — professionals use these instead of hand-coding lists and searches. The kitchen-appliance analogy: use the ready tools so you focus on the actual problem.");
}

/* ---------------- 5 — THREE PARTS ---------------- */
{
  const s = slide();
  header(s, "The STL Has Three Parts");
  const steps=[["Containers","hold your data","vector, stack, map…"],["Iterators","walk through a container","begin, end"],["Algorithms","do work on the data","sort, find, count"]];
  steps.forEach((r,i)=>{
    const cx=0.6+i*4.15;
    card(s,cx,2.0,3.85,3.2,WHITE);
    badge(s,cx+1.42,2.35,1.0,[TEAL,SEA,AMBER][i],String(i+1),i===2?DARK:WHITE);
    s.addText(r[0],{x:cx+0.2,y:3.55,w:3.45,h:0.5,fontFace:BODY,fontSize:19,bold:true,color:INK,align:"center"});
    s.addText(r[1],{x:cx+0.3,y:4.1,w:3.25,h:0.5,fontFace:BODY,fontSize:14,color:INK,align:"center"});
    s.addText(r[2],{x:cx+0.3,y:4.55,w:3.25,h:0.5,fontFace:MONO,fontSize:12.5,color:TEAL,align:"center"});
  });
  s.addText("Containers store · iterators move through · algorithms process. That's the whole STL.",
    {x:0.6,y:5.55,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL,align:"center"});
  s.addNotes("Give them the map of the STL: containers (hold data), iterators (move through data), algorithms (act on data). Everything today fits one of these three. Repeat the one-line summary so the structure sticks.");
}

/* ---------------- 6 — DIVIDER: SEQUENCE ---------------- */
divider("Sequence Containers", "01", "Items kept in order: vector, list, deque").addNotes(
  "First family: sequence containers keep items in a line, in the order you add them.");

/* ---------------- 7 — VECTOR ---------------- */
{
  const s = slide();
  header(s, "vector — a Growable Array");
  card(s,0.6,1.6,12.15,0.9,CARD);
  s.addText([
    {text:"vector  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"like an array, but it grows and shrinks by itself. The one you'll use most.",options:{color:INK,fontSize:16}},
  ],{x:1.0,y:1.6,w:11.4,h:0.9,fontFace:BODY,valign:"middle"});
  code(s,0.6,2.75,7.4,3.1,[
    {text:"#include <vector>",options:{color:"7FD4E0",breakLine:true}},
    {text:"vector<int> nums;",options:{color:"F4C77B",breakLine:true}},
    {text:"nums.push_back(10);   ",options:{color:"E8F4F6"}},{text:"// add",options:{color:"6F9BB0",breakLine:true}},
    {text:"nums.push_back(20);",options:{color:"E8F4F6",breakLine:true}},
    {text:"cout << nums[0];      ",options:{color:"E8F4F6"}},{text:"// 10",options:{color:"6F9BB0",breakLine:true}},
    {text:"cout << nums.size();  ",options:{color:"E8F4F6"}},{text:"// 2",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,8.15,2.75,4.6,3.1,WHITE);
  s.addText("Key moves",{x:8.45,y:2.95,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"push_back()",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:13.5}},{text:" add to the end\n\n",options:{fontSize:13.5,color:MUTE,breakLine:true}},
    {text:"[i]",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:13.5}},{text:" access like an array\n\n",options:{fontSize:13.5,color:MUTE,breakLine:true}},
    {text:"size()",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:13.5}},{text:" how many items now",options:{fontSize:13.5,color:MUTE}},
  ],{x:8.45,y:3.45,w:4.1,h:2.3,fontFace:BODY,valign:"top"});
  s.addNotes("vector is the STAR of the STL — a resizable array. push_back adds and it grows automatically (no fixed size to guess). Access with [i] like an array; size() gives the current count. This is the one to actually practice. Contrast with Week 9 arrays: same indexing, but it grows.");
}

/* ---------------- 8 — VECTOR LOOP ---------------- */
{
  const s = slide();
  header(s, "Looping Through a vector");
  code(s,0.6,1.9,7.4,2.6,[
    {text:"vector<int> nums = {10, 20, 30};",options:{color:"F4C77B",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"for (int x : nums) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << x << \" \";",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.15,1.9,4.6,2.6,DARK);
  s.addText("Output",{x:8.45,y:2.1,w:4,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:SEA});
  s.addShape("rect",{x:8.45,y:2.55,w:4.0,h:1.5,fill:{color:"000000"}});
  s.addText("10 20 30",{x:8.65,y:2.7,w:3.6,h:1.2,fontFace:MONO,fontSize:15,color:"5AE68A",valign:"top"});
  s.addText([
    {text:"for (int x : nums)  ",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:15}},
    {text:"is a range-based for loop — \"for each item x in nums.\" No index needed.",options:{fontFace:BODY,color:INK,fontSize:15}},
  ],{x:0.6,y:4.85,w:12,h:0.6,valign:"top"});
  s.addText("It works on most STL containers — a clean way to visit every item.",
    {x:0.6,y:5.55,w:12,h:0.5,fontFace:BODY,fontSize:14,italic:true,color:MUTE});
  s.addNotes("The range-based for ('for each x in nums') is the easiest way to walk a vector — no index, no size, no off-by-one. Read it in plain English. It works on nearly all STL containers, so teach it as the go-to loop. Regular index loops still work too.");
}

/* ---------------- NEW — VECTOR MORE OPS ---------------- */
{
  const s = slide();
  header(s, "vector — A Few More Moves");
  code(s,0.6,1.9,7.4,3.5,[
    {text:"vector<int> v = {10, 20, 30};",options:{color:"F4C77B",breakLine:true}},
    {text:"v.pop_back();       ",options:{color:"E8F4F6"}},{text:"// remove last → 10 20",options:{color:"6F9BB0",breakLine:true}},
    {text:"cout << v.front();  ",options:{color:"E8F4F6"}},{text:"// 10 (first)",options:{color:"6F9BB0",breakLine:true}},
    {text:"cout << v.back();   ",options:{color:"E8F4F6"}},{text:"// 20 (last)",options:{color:"6F9BB0",breakLine:true}},
    {text:"cout << v.empty();  ",options:{color:"E8F4F6"}},{text:"// 0 (not empty)",options:{color:"6F9BB0",breakLine:true}},
    {text:"v.clear();          ",options:{color:"E8F4F6"}},{text:"// remove everything",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,8.15,1.9,4.6,3.5,CARD);
  s.addText("Handy methods",{x:8.45,y:2.1,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"pop_back()",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:13}},{text:" remove last\n\n",options:{fontSize:13,color:MUTE,breakLine:true}},
    {text:"front() / back()",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:13}},{text:" first / last\n\n",options:{fontSize:13,color:MUTE,breakLine:true}},
    {text:"empty()",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:13}},{text:" is it empty?\n\n",options:{fontSize:13,color:MUTE,breakLine:true}},
    {text:"clear()",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:13}},{text:" remove all",options:{fontSize:13,color:MUTE}},
  ],{x:8.45,y:2.55,w:4.1,h:2.8,fontFace:BODY,valign:"top"});
  s.addText("Many STL containers share these same friendly method names.",{x:0.6,y:5.6,w:12,h:0.4,fontFace:BODY,fontSize:13,italic:true,color:MUTE});
  s.addNotes("A few more vector methods so they can do real work: pop_back (remove end), front/back (peek the ends), empty (check), clear (wipe). Note empty() prints 0/1 (false/true). Reassure — same naming shows up across containers, so learning vector helps everywhere.");
}

/* ---------------- NEW — ARRAY vs VECTOR ---------------- */
{
  const s = slide();
  header(s, "Array vs vector");
  card(s,0.6,1.95,6.0,4.1,WHITE);
  s.addText("Array",{x:0.95,y:2.2,w:5,h:0.5,fontFace:MONO,fontSize:19,bold:true,color:MUTE});
  s.addText(bullets(["Fixed size — decided up front","Access with [i]","Cannot grow or shrink","Built into the language"],{fontSize:14.5,color:INK}),{x:0.95,y:2.85,w:5.1,h:3.0,valign:"top"});
  card(s,6.95,1.95,5.8,4.1,CARD);
  s.addText("vector",{x:7.3,y:2.2,w:5,h:0.5,fontFace:MONO,fontSize:19,bold:true,color:TEAL});
  s.addText(bullets(["Grows and shrinks anytime","Access with [i] too","push_back, size(), clear()","Needs #include <vector>"],{fontSize:14.5,color:INK}),{x:7.3,y:2.85,w:5.1,h:3.0,valign:"top"});
  s.addText("Rule of thumb: not sure how many items you'll have? Use a vector.",
    {x:0.6,y:5.45,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,bold:true,color:TEAL,align:"center"});
  s.addNotes("Direct comparison to Week 9 arrays. Same [i] access, but vector resizes itself — no guessing the size. The practical rule: unknown or changing count → vector. Arrays are still fine when the size is truly fixed and known.");
}

/* ---------------- NEW — VECTOR GROWS VISUAL ---------------- */
{
  const s = slide();
  header(s, "A vector Grows On Demand");
  const states=[["start: empty", []],["push_back(10)", [10]],["push_back(20)", [10,20]],["push_back(30)", [10,20,30]]];
  states.forEach((st,i)=>{
    const cy=1.95+i*1.15;
    s.addText(st[0],{x:0.6,y:cy,w:3.3,h:0.85,fontFace:MONO,fontSize:14,color:INK,valign:"middle"});
    if(st[1].length===0){
      s.addShape("roundRect",{x:4.1,y:cy+0.1,w:1.3,h:0.65,rectRadius:0.05,fill:{color:CARD},line:{color:LINEC,width:1}});
      s.addText("empty",{x:4.1,y:cy+0.1,w:1.3,h:0.65,align:"center",valign:"middle",fontFace:BODY,fontSize:11,color:MUTE});
    } else {
      st[1].forEach((v,j)=>{
        const bx=4.1+j*1.35;
        s.addShape("rect",{x:bx,y:cy+0.05,w:1.25,h:0.7,fill:{color:j===st[1].length-1?SEA:WHITE},line:{color:TEAL,width:1.25}});
        s.addText(String(v),{x:bx,y:cy+0.05,w:1.25,h:0.7,align:"center",valign:"middle",fontFace:MONO,fontSize:16,bold:true,color:j===st[1].length-1?WHITE:INK});
      });
    }
  });
  s.addText("Each push_back adds a new box at the end — the vector resizes itself automatically.",
    {x:0.6,y:6.5,w:12,h:0.4,fontFace:BODY,fontSize:14,italic:true,color:TEAL,align:"center"});
  s.addNotes("Show the growth visually: empty → one box → two → three, each push_back adding a box (highlighted) at the end. This is the superpower over arrays: no fixed size, it grows as you add. Point at each new box appearing.");
}

/* ---------------- 9 — LIST ---------------- */
containerSlide("list — a Chain of Items", "list",
  "like train cars linked together — easy to add or remove one anywhere in the middle.",
  "#include <list>",
  [
    {text:"#include <list>",options:{color:"7FD4E0",breakLine:true}},
    {text:"list<int> L;",options:{color:"F4C77B",breakLine:true}},
    {text:"L.push_back(3);   ",options:{color:"E8F4F6"}},{text:"// add end",options:{color:"6F9BB0",breakLine:true}},
    {text:"L.push_front(1);  ",options:{color:"E8F4F6"}},{text:"// add front",options:{color:"6F9BB0",breakLine:true}},
    {text:"// now: 1, 3",options:{color:"6F9BB0",breakLine:false}},
  ],
  ["You add/remove items in the middle often","Random [i] access is not needed"]
).addNotes("list = a linked chain (train cars). Its strength: cheap insert/remove ANYWHERE, including the middle. Trade-off: no fast [i] access like vector. Keep it to the purpose — when you're constantly inserting/removing, a list fits.");

/* ---------------- 10 — DEQUE ---------------- */
containerSlide("deque — Add at Both Ends", "deque",
  "a double-ended queue (say \"deck\") — add or remove quickly at the FRONT and the BACK.",
  "#include <deque>",
  [
    {text:"#include <deque>",options:{color:"7FD4E0",breakLine:true}},
    {text:"deque<int> d;",options:{color:"F4C77B",breakLine:true}},
    {text:"d.push_back(2);   ",options:{color:"E8F4F6"}},{text:"// add end",options:{color:"6F9BB0",breakLine:true}},
    {text:"d.push_front(1);  ",options:{color:"E8F4F6"}},{text:"// add front",options:{color:"6F9BB0",breakLine:true}},
    {text:"// now: 1, 2",options:{color:"6F9BB0",breakLine:false}},
  ],
  ["You need fast add/remove at BOTH ends","Like a line people join from either side"]
).addNotes("deque = 'deck', a double-ended queue. Like a vector but also fast at the FRONT. Use when you push/pop at both ends. Pronounce it 'deck'. Keep to purpose — it's the both-ends container.");

/* ---------------- 11 — DIVIDER: ADAPTORS ---------------- */
divider("Container Adaptors", "02", "Special-order containers: stack and queue").addNotes(
  "Second family: adaptors enforce a specific ORDER of access — last-in-first-out, or first-in-first-out.");

/* ---------------- 12 — STACK ---------------- */
{
  const s = slide();
  header(s, "stack — Last In, First Out (LIFO)");
  card(s,0.6,1.6,12.15,0.9,CARD);
  s.addText([
    {text:"stack  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"like a stack of plates — you add and remove from the TOP only. Last one in is first one out.",options:{color:INK,fontSize:16}},
  ],{x:1.0,y:1.6,w:11.4,h:0.9,fontFace:BODY,valign:"middle"});
  code(s,0.6,2.75,7.4,3.0,[
    {text:"#include <stack>",options:{color:"7FD4E0",breakLine:true}},
    {text:"stack<int> s;",options:{color:"F4C77B",breakLine:true}},
    {text:"s.push(1); s.push(2);",options:{color:"E8F4F6",breakLine:true}},
    {text:"cout << s.top();  ",options:{color:"E8F4F6"}},{text:"// 2 (last in)",options:{color:"6F9BB0",breakLine:true}},
    {text:"s.pop();          ",options:{color:"E8F4F6"}},{text:"// remove the 2",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,8.15,2.75,4.6,3.0,WHITE);
  s.addText("Use it when…",{x:8.45,y:2.95,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText(bullets(["The newest item is handled first","Undo history, back button","push, top, pop"],{fontSize:14.5,color:INK}),{x:8.45,y:3.45,w:4.1,h:2.2,valign:"top"});
  s.addText("Add  #include <stack>  at the top.",{x:0.6,y:5.9,w:12,h:0.4,fontFace:BODY,fontSize:13,italic:true,color:MUTE});
  s.addNotes("stack = LIFO, a pile of plates. You only touch the top: push (add), top (peek), pop (remove). Last in, first out. Real uses: undo history, the browser back button. Do the plates gesture — stacking and taking from the top.");
}

/* ---------------- NEW — STACK VISUAL ---------------- */
{
  const s = slide();
  header(s, "stack in Action (LIFO)");
  s.addText("push adds on top; pop removes from the top. The last one in is the first one out.",
    {x:0.6,y:1.6,w:12,h:0.5,fontFace:BODY,fontSize:16,color:INK});
  const items=[["3","← top   (pushed last, pops first)"],["2",""],["1","← bottom   (pushed first)"]];
  items.forEach((it,i)=>{
    const by=2.5+i*0.85;
    s.addShape("roundRect",{x:3.0,y:by,w:2.8,h:0.72,rectRadius:0.06,fill:{color:i===0?SEA:WHITE},line:{color:TEAL,width:1.5}});
    s.addText(it[0],{x:3.0,y:by,w:2.8,h:0.72,align:"center",valign:"middle",fontFace:MONO,fontSize:18,bold:true,color:i===0?WHITE:INK});
    if(it[1]) s.addText(it[1],{x:6.1,y:by,w:5.5,h:0.72,valign:"middle",fontFace:BODY,fontSize:14,color:MUTE});
  });
  s.addText("s.push(1); s.push(2); s.push(3);   then   s.pop()  removes the 3 first.",
    {x:0.6,y:5.55,w:12,h:0.5,fontFace:MONO,fontSize:14,italic:true,color:TEAL,align:"center"});
  s.addNotes("Visual for LIFO. Boxes stacked vertically; you only touch the TOP (highlighted). push(3) sits on top, and pop() takes it first. Do the plate-stacking gesture. This picture cements why it's 'last in, first out'.");
}

/* ---------------- 13 — QUEUE ---------------- */
{
  const s = slide();
  header(s, "queue — First In, First Out (FIFO)");
  card(s,0.6,1.6,12.15,0.9,CARD);
  s.addText([
    {text:"queue  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"like a line at the canteen — first to arrive is first to be served. Add at back, remove at front.",options:{color:INK,fontSize:16}},
  ],{x:1.0,y:1.6,w:11.4,h:0.9,fontFace:BODY,valign:"middle"});
  code(s,0.6,2.75,7.4,3.0,[
    {text:"#include <queue>",options:{color:"7FD4E0",breakLine:true}},
    {text:"queue<int> q;",options:{color:"F4C77B",breakLine:true}},
    {text:"q.push(1); q.push(2);",options:{color:"E8F4F6",breakLine:true}},
    {text:"cout << q.front();  ",options:{color:"E8F4F6"}},{text:"// 1 (first in)",options:{color:"6F9BB0",breakLine:true}},
    {text:"q.pop();            ",options:{color:"E8F4F6"}},{text:"// remove the 1",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,8.15,2.75,4.6,3.0,WHITE);
  s.addText("Use it when…",{x:8.45,y:2.95,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText(bullets(["Items are handled in arrival order","Print jobs, ticket lines","push, front, pop"],{fontSize:14.5,color:INK}),{x:8.45,y:3.45,w:4.1,h:2.2,valign:"top"});
  s.addText("Add  #include <queue>  at the top.",{x:0.6,y:5.9,w:12,h:0.4,fontFace:BODY,fontSize:13,italic:true,color:MUTE});
  s.addNotes("queue = FIFO, a fair line. Add at the back (push), serve from the front (front, pop). First in, first out. Real uses: print queues, ticket systems, anything 'first come, first served'. Contrast directly with stack (LIFO) — the pair sticks better together.");
}

/* ---------------- NEW — QUEUE VISUAL ---------------- */
{
  const s = slide();
  header(s, "queue in Action (FIFO)");
  s.addText("push adds at the BACK; pop removes from the FRONT — a fair line.",
    {x:0.6,y:1.6,w:12,h:0.5,fontFace:BODY,fontSize:16,color:INK});
  const vals=[1,2,3,4];
  vals.forEach((v,i)=>{
    const bx=2.8+i*1.75;
    s.addShape("rect",{x:bx,y:3.0,w:1.5,h:0.95,fill:{color:i===0?SEA:WHITE},line:{color:TEAL,width:1.5}});
    s.addText(String(v),{x:bx,y:3.0,w:1.5,h:0.95,align:"center",valign:"middle",fontFace:MONO,fontSize:18,bold:true,color:i===0?WHITE:INK});
  });
  s.addText("↑ front — leaves first",{x:2.8,y:4.1,w:2.6,h:0.4,fontFace:BODY,fontSize:12.5,bold:true,color:TEAL});
  s.addText("↑ back — joins here",{x:8.05,y:4.1,w:2.6,h:0.4,fontFace:BODY,fontSize:12.5,bold:true,color:AMBER});
  s.addText("q.pop() removes the 1 (front);   q.push(5) adds at the back.",
    {x:0.6,y:5.4,w:12,h:0.5,fontFace:MONO,fontSize:14,italic:true,color:TEAL,align:"center"});
  s.addNotes("Visual for FIFO. Boxes in a horizontal line; you serve from the FRONT (highlighted) and add at the BACK. pop() removes the 1 (waited longest); push adds at the end. The canteen-line image makes it obvious.");
}

/* ---------------- 14 — DIVIDER: ASSOCIATIVE ---------------- */
divider("Associative Containers", "03", "Look things up fast: set and map").addNotes(
  "Third family: associative containers organize data for fast lookup — unique items (set) or key→value pairs (map).");

/* ---------------- 15 — SET ---------------- */
containerSlide("set — Only Unique Items", "set",
  "keeps a collection with NO duplicates, automatically kept in sorted order.",
  "#include <set>",
  [
    {text:"#include <set>",options:{color:"7FD4E0",breakLine:true}},
    {text:"set<int> s;",options:{color:"F4C77B",breakLine:true}},
    {text:"s.insert(5);",options:{color:"E8F4F6",breakLine:true}},
    {text:"s.insert(5);  ",options:{color:"E8F4F6"}},{text:"// ignored (dup)",options:{color:"6F9BB0",breakLine:true}},
    {text:"// s has just one 5",options:{color:"6F9BB0",breakLine:false}},
  ],
  ["You want no duplicates","You need a quick \"is it in here?\" check"]
).addNotes("set = unique items only, auto-sorted. Adding a duplicate does nothing. Great for 'keep one of each' and fast membership checks (is this ID already used?). Analogy: a guest list where each name appears once.");

/* ---------------- 16 — MAP ---------------- */
{
  const s = slide();
  header(s, "map — Key → Value Pairs");
  card(s,0.6,1.6,12.15,0.9,CARD);
  s.addText([
    {text:"map  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"like a dictionary or a contact list — look up a VALUE using a KEY (a name, an ID).",options:{color:INK,fontSize:16}},
  ],{x:1.0,y:1.6,w:11.4,h:0.9,fontFace:BODY,valign:"middle"});
  code(s,0.6,2.75,7.4,3.0,[
    {text:"#include <map>",options:{color:"7FD4E0",breakLine:true}},
    {text:"map<string, int> age;",options:{color:"F4C77B",breakLine:true}},
    {text:"age[\"Ana\"] = 17;",options:{color:"E8F4F6",breakLine:true}},
    {text:"age[\"Ben\"] = 18;",options:{color:"E8F4F6",breakLine:true}},
    {text:"cout << age[\"Ana\"];  ",options:{color:"E8F4F6"}},{text:"// 17",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,8.15,2.75,4.6,3.0,WHITE);
  s.addText("Use it when…",{x:8.45,y:2.95,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText(bullets(["You look things up by a name/ID","Contacts, word counts, prices","key → value"],{fontSize:14.5,color:INK}),{x:8.45,y:3.45,w:4.1,h:2.2,valign:"top"});
  s.addText("Add  #include <map>  at the top.",{x:0.6,y:5.9,w:12,h:0.4,fontFace:BODY,fontSize:13,italic:true,color:MUTE});
  s.addNotes("map = key→value, like a dictionary or phone contacts. Look up a value by its key: age[\"Ana\"] gives 17. Keys are unique. Real uses: contacts, counting word frequencies, name→price. The 'dictionary' analogy is the clearest — a word (key) gives a definition (value).");
}

/* ---------------- NEW — MAP VISUAL ---------------- */
{
  const s = slide();
  header(s, "Inside a map — Key → Value");
  s.addText("A map stores pairs: each unique KEY points to a VALUE.",{x:0.6,y:1.6,w:12,h:0.5,fontFace:BODY,fontSize:16,color:INK});
  // table header
  s.addShape("rect",{x:3.7,y:2.3,w:2.9,h:0.55,fill:{color:TEAL}});
  s.addText("KEY",{x:3.7,y:2.3,w:2.9,h:0.55,align:"center",valign:"middle",fontFace:BODY,fontSize:14,bold:true,color:WHITE});
  s.addShape("rect",{x:6.6,y:2.3,w:2.9,h:0.55,fill:{color:AMBER}});
  s.addText("VALUE",{x:6.6,y:2.3,w:2.9,h:0.55,align:"center",valign:"middle",fontFace:BODY,fontSize:14,bold:true,color:DARK});
  const rows=[["\"Ana\"","17"],["\"Ben\"","18"],["\"Cy\"","16"]];
  rows.forEach((r,i)=>{
    const ry=2.85+i*0.62;
    s.addShape("rect",{x:3.7,y:ry,w:2.9,h:0.62,fill:{color:i%2?WHITE:CARD},line:{color:LINEC,width:0.75}});
    s.addText(r[0],{x:3.7,y:ry,w:2.9,h:0.62,align:"center",valign:"middle",fontFace:MONO,fontSize:15,color:INK});
    s.addShape("rect",{x:6.6,y:ry,w:2.9,h:0.62,fill:{color:i%2?WHITE:CARD},line:{color:LINEC,width:0.75}});
    s.addText(r[1],{x:6.6,y:ry,w:2.9,h:0.62,align:"center",valign:"middle",fontFace:MONO,fontSize:15,bold:true,color:TEAL});
  });
  s.addText("age[\"Ben\"] jumps straight to 18 — no searching through a list, item by item.",
    {x:0.6,y:5.1,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL,align:"center"});
  s.addNotes("Visual for map: a two-column table, key → value. Looking up a key goes straight to its value — that's the speed advantage over scanning a list. Keys are unique. The dictionary/contacts image plus this table make it concrete.");
}

/* ---------------- NEW — MAP VOTE COUNTER ---------------- */
{
  const s = slide();
  header(s, "Real Example — Counting with map");
  code(s,0.6,1.9,7.4,3.2,[
    {text:"#include <map>",options:{color:"7FD4E0",breakLine:true}},
    {text:"map<string, int> votes;",options:{color:"F4C77B",breakLine:true}},
    {text:"votes[\"Ana\"]++;",options:{color:"E8F4F6",breakLine:true}},
    {text:"votes[\"Ben\"]++;",options:{color:"E8F4F6",breakLine:true}},
    {text:"votes[\"Ana\"]++;",options:{color:"E8F4F6",breakLine:true}},
    {text:"cout << votes[\"Ana\"];  ",options:{color:"E8F4F6"}},{text:"// 2",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,8.15,1.9,4.6,3.2,CARD);
  s.addText("Perfect for tallies",{x:8.45,y:2.1,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText("The key is the name; the value is the count. votes[\"Ana\"]++ adds one each time Ana is seen — the map handles a new name or an existing one automatically.",
    {x:8.45,y:2.55,w:4.1,h:2.5,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  s.addText("Same idea counts words in a paragraph, items in a cart, or likes per post.",
    {x:0.6,y:5.35,w:12,h:0.5,fontFace:BODY,fontSize:14,italic:true,color:TEAL});
  s.addNotes("A real, relatable use of map: counting. votes[name]++ tallies each occurrence — if the key is new, it starts at 0 then becomes 1. This 'count things by name' pattern is everywhere (word counts, vote tallies, inventory). Shows why map is worth knowing.");
}

/* ---------------- 17 — DIVIDER: ITERATORS & ALGORITHMS ---------------- */
divider("Iterators & Algorithms", "04", "Moving through data, and acting on it").addNotes(
  "The other two parts of the STL: iterators (walk a container) and algorithms (ready-made operations).");

/* ---------------- 18 — ITERATORS ---------------- */
{
  const s = slide();
  header(s, "Iterators — Walking a Container");
  card(s,0.6,1.6,12.15,0.9,CARD);
  s.addText([
    {text:"An iterator  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"is like a finger that points at one item and can move to the next — a pointer-style way to visit each item.",options:{color:INK,fontSize:16}},
  ],{x:1.0,y:1.6,w:11.4,h:0.9,fontFace:BODY,valign:"middle"});
  code(s,0.6,2.75,7.4,2.7,[
    {text:"vector<int> v = {1, 2, 3};",options:{color:"F4C77B",breakLine:true}},
    {text:"for (auto it = v.begin();",options:{color:"E8F4F6",breakLine:true}},
    {text:"     it != v.end(); ++it) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << *it;   ",options:{color:"E8F4F6"}},{text:"// 1 2 3",options:{color:"6F9BB0",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.15,2.75,4.6,2.7,CARD);
  s.addText("The pieces",{x:8.45,y:2.95,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"begin()",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:13}},{text:" first item\n",options:{fontSize:13,color:MUTE,breakLine:true,paraSpaceAfter:3}},
    {text:"end()",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:13}},{text:" just past the last\n",options:{fontSize:13,color:MUTE,breakLine:true,paraSpaceAfter:3}},
    {text:"++it",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:13}},{text:" move to next\n",options:{fontSize:13,color:MUTE,breakLine:true,paraSpaceAfter:3}},
    {text:"*it",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:13}},{text:" the value here",options:{fontSize:13,color:MUTE}},
  ],{x:8.45,y:3.4,w:4.1,h:2.0,fontFace:BODY,valign:"top"});
  s.addText("The range-based for (for x : v) is the easy shortcut — but this is what runs underneath.",
    {x:0.6,y:5.6,w:12,h:0.5,fontFace:BODY,fontSize:14,italic:true,color:TEAL});
  s.addNotes("An iterator is a 'finger' pointing at an item; ++it moves it forward, *it reads the value (note the * from pointers week). begin() = first, end() = just past the last (so the loop stops). Reassure: the range-based for they already know is the friendly shortcut — this is the machinery beneath it. Keep it light.");
}

/* ---------------- 19 — ALGORITHMS ---------------- */
{
  const s = slide();
  header(s, "Algorithms — Ready-Made Operations");
  card(s,0.6,1.6,12.15,0.9,CARD);
  s.addText([
    {text:"STL algorithms  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"are built-in functions that do common jobs — sort, find, count — on your containers.",options:{color:INK,fontSize:16}},
  ],{x:1.0,y:1.6,w:11.4,h:0.9,fontFace:BODY,valign:"middle"});
  code(s,0.6,2.75,7.4,3.0,[
    {text:"#include <algorithm>",options:{color:"7FD4E0",breakLine:true}},
    {text:"vector<int> v = {3, 1, 2};",options:{color:"F4C77B",breakLine:true}},
    {text:"sort(v.begin(), v.end());",options:{color:"E8F4F6",breakLine:true}},
    {text:"// v is now 1, 2, 3",options:{color:"6F9BB0",breakLine:true}},
    {text:"find(v.begin(), v.end(), 2);",options:{color:"E8F4F6",breakLine:true}},
    {text:"// searches for a 2",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,8.15,2.75,4.6,3.0,WHITE);
  s.addText("Common ones",{x:8.45,y:2.95,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"sort()",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:13.5}},{text:" put in order\n\n",options:{fontSize:13.5,color:MUTE,breakLine:true}},
    {text:"find()",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:13.5}},{text:" search for a value\n\n",options:{fontSize:13.5,color:MUTE,breakLine:true}},
    {text:"count()",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:13.5}},{text:" how many of a value",options:{fontSize:13.5,color:MUTE}},
  ],{x:8.45,y:3.45,w:4.1,h:2.2,fontFace:BODY,valign:"top"});
  s.addText("You'd have written loops for these before — now one line does it, correctly.",
    {x:0.6,y:5.9,w:12,h:0.4,fontFace:BODY,fontSize:13,italic:true,color:MUTE});
  s.addNotes("Algorithms = ready-made functions on containers. sort() orders a vector in one line; find() searches; count() tallies. Point out they hand a begin/end range (the iterators from the last slide). The lesson: professionals reach for these instead of writing (and debugging) their own loops.");
}

/* ---------------- NEW — SORTING ORDERS ---------------- */
{
  const s = slide();
  header(s, "Sorting in Different Orders");
  code(s,0.6,1.9,7.4,3.0,[
    {text:"vector<int> v = {3, 1, 2};",options:{color:"F4C77B",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"sort(v.begin(), v.end());",options:{color:"E8F4F6"}},{text:"   // 1 2 3",options:{color:"6F9BB0",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"sort(v.rbegin(), v.rend());",options:{color:"E8F4F6"}},{text:" // 3 2 1",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,8.15,1.9,4.6,3.0,CARD);
  s.addText("One tool, both ways",{x:8.45,y:2.1,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"begin, end",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:13.5}},{text:" → ascending (low to high)\n\n",options:{fontSize:13.5,color:MUTE,breakLine:true}},
    {text:"rbegin, rend",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:13.5}},{text:" → descending (high to low)",options:{fontSize:13.5,color:MUTE}},
  ],{x:8.45,y:2.55,w:4.1,h:2.3,fontFace:BODY,valign:"top"});
  s.addText("Same sort(), different iterators — forward for smallest-first, reverse for largest-first.",
    {x:0.6,y:5.1,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("Extend sort(): the default (begin/end) goes low-to-high; the reverse iterators (rbegin/rend) go high-to-low. Same one-line tool, just a different range. Handy for leaderboards (highest first) vs rankings (lowest first). Keep it light — the concept, not deep iterator theory.");
}

/* ---------------- 20 — DIVIDER: CHOOSING ---------------- */
divider("Choosing the Right Container", "05", "The core skill: match the tool to the job").addNotes(
  "This is the CLO 3 payoff — given a problem, pick the container that fits.");

/* ---------------- 21 — DECISION TABLE ---------------- */
{
  const s = slide();
  header(s, "Which Container for Which Job?");
  const rows=[
    ["A growable list of items","vector"],
    ["Add/remove at both ends","deque"],
    ["Lots of inserting in the middle","list"],
    ["Newest handled first (undo)","stack"],
    ["First come, first served","queue"],
    ["Only unique items","set"],
    ["Look up a value by a key","map"],
  ];
  s.addText("YOU NEED…",{x:0.95,y:1.65,w:6,h:0.35,fontFace:BODY,fontSize:12,bold:true,color:MUTE});
  s.addText("USE…",{x:8.6,y:1.65,w:4,h:0.35,fontFace:BODY,fontSize:12,bold:true,color:MUTE});
  rows.forEach((r,i)=>{
    const cy=2.05+i*0.72;
    card(s,0.6,cy,7.7,0.62,i%2?WHITE:CARD);
    s.addText(r[0],{x:0.95,y:cy,w:7.2,h:0.62,fontFace:BODY,fontSize:14.5,color:INK,valign:"middle"});
    card(s,8.5,cy,4.25,0.62,WHITE);
    s.addText(r[1],{x:8.8,y:cy,w:3.8,h:0.62,fontFace:MONO,fontSize:15,bold:true,color:TEAL,valign:"middle"});
  });
  s.addNotes("The most important slide for CLO 3. Cover the right column and have the class pick the container for each need. This 'match tool to job' skill is exactly what the ILO asks. Screenshot-worthy reference — tell them it's fair game to keep.");
}

/* ---------------- NEW — REAL WORLD USES ---------------- */
{
  const s = slide();
  header(s, "Real-World Uses");
  const items=[
    ["Playlist / cart","vector — ordered, growable list"],
    ["Undo history","stack — newest change undone first"],
    ["Print / ticket line","queue — first come, first served"],
    ["Phone contacts","map — name → number"],
    ["Unique hashtags","set — no duplicates"],
    ["Editing a document","list — insert/remove anywhere"],
  ];
  const cols=2, cw=5.9, ch=1.5, x0=0.6, y0=1.8, gx=0.35, gy=0.25;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    s.addText(it[0],{x:cx+0.35,y:cy+0.25,w:cw-0.6,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:INK});
    s.addText(it[1],{x:cx+0.35,y:cy+0.78,w:cw-0.6,h:0.55,fontFace:BODY,fontSize:13.5,color:MUTE,valign:"top"});
  });
  s.addNotes("Ground every container in something real: playlist=vector, undo=stack, print queue=queue, contacts=map, unique tags=set, document editing=list. Ask the class for more of their own. Seeing real apps behind each container makes the 'which one?' choice intuitive — the CLO 3 skill.");
}

/* ---------------- 22 — COMMON NOTES ---------------- */
{
  const s = slide();
  header(s, "Good-to-Know Notes");
  const rows=[["Forgot the #include","Each container needs its header (<vector>…)"],["vector<int> — what's <int>?","The type it holds: <int>, <string>…"],["Using [i] on a stack/queue","Those only allow top/front, not [i]"],["Hand-coding sort/search","Use sort() and find() instead"]];
  s.addText("Watch out",{x:1.9,y:1.75,w:4.5,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:RED});
  s.addText("Note",{x:8.1,y:1.75,w:4.5,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  rows.forEach((r,i)=>{
    const cy=2.25+i*1.02;
    card(s,0.6,cy,6.1,0.85,REDBG);
    s.addText(r[0],{x:0.95,y:cy,w:5.5,h:0.85,fontFace:BODY,fontSize:13.5,color:REDINK,valign:"middle"});
    s.addText("→",{x:6.75,y:cy,w:0.55,h:0.85,fontFace:BODY,fontSize:22,bold:true,color:AMBER,align:"center",valign:"middle"});
    card(s,7.35,cy,5.4,0.85,CARD);
    s.addText(r[1],{x:7.65,y:cy,w:4.8,h:0.85,fontFace:BODY,fontSize:13.5,color:INK,valign:"middle"});
  });
  s.addNotes("Practical reminders: each container needs its own #include; the <type> in the angle brackets says what it holds (vector<int> = ints); stack/queue don't support [i]; and prefer the built-in sort/find over hand-written loops. Match a stuck student's issue to a row.");
}

/* ---------------- NEW — PREDICT 1 ---------------- */
{
  const s = slide();
  header(s, "Predict the Output (1)");
  s.addText("Trace each by hand. What prints?",{x:0.6,y:1.6,w:12,h:0.4,fontFace:BODY,fontSize:15,color:INK});
  code(s,0.6,2.15,5.9,2.6,[
    {text:"vector<int> v;",options:{color:"F4C77B",breakLine:true}},
    {text:"v.push_back(5);",options:{color:"E8F4F6",breakLine:true}},
    {text:"v.push_back(8);",options:{color:"E8F4F6",breakLine:true}},
    {text:"v.push_back(2);",options:{color:"E8F4F6",breakLine:true}},
    {text:"cout << v.size() << \" \" << v[1];",options:{color:"E8F4F6",breakLine:false}},
  ]);
  code(s,6.85,2.15,5.9,2.6,[
    {text:"stack<int> s;",options:{color:"F4C77B",breakLine:true}},
    {text:"s.push(1);",options:{color:"E8F4F6",breakLine:true}},
    {text:"s.push(2);",options:{color:"E8F4F6",breakLine:true}},
    {text:"s.push(3);",options:{color:"E8F4F6",breakLine:true}},
    {text:"s.pop(); cout << s.top();",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,0.6,4.9,5.9,0.95,CARD);
  s.addText([{text:"Answer:  ",options:{bold:true,color:TEAL,fontSize:15}},{text:"3 8   (size 3, v[1]=8)",options:{color:INK,fontSize:15}}],{x:0.9,y:4.9,w:5.4,h:0.95,valign:"middle",fontFace:BODY});
  card(s,6.85,4.9,5.9,0.95,CARD);
  s.addText([{text:"Answer:  ",options:{bold:true,color:TEAL,fontSize:15}},{text:"2   (pop removed 3, top is 2)",options:{color:INK,fontSize:15}}],{x:7.15,y:4.9,w:5.4,h:0.95,valign:"middle",fontFace:BODY});
  s.addNotes("Cover the answers first. Left: three push_backs → size 3; v[1] is the SECOND item, 8 (index from 0). Right: LIFO — pop removes the last pushed (3), so top is 2. Both reinforce core behaviors. Reveal after they commit.");
}

/* ---------------- NEW — PREDICT 2 ---------------- */
{
  const s = slide();
  header(s, "Predict the Output (2)");
  s.addText("Trace each by hand. What prints?",{x:0.6,y:1.6,w:12,h:0.4,fontFace:BODY,fontSize:15,color:INK});
  code(s,0.6,2.15,5.9,2.6,[
    {text:"queue<int> q;",options:{color:"F4C77B",breakLine:true}},
    {text:"q.push(4);",options:{color:"E8F4F6",breakLine:true}},
    {text:"q.push(7);",options:{color:"E8F4F6",breakLine:true}},
    {text:"q.pop();",options:{color:"E8F4F6",breakLine:true}},
    {text:"cout << q.front();",options:{color:"E8F4F6",breakLine:false}},
  ]);
  code(s,6.85,2.15,5.9,2.6,[
    {text:"map<string,int> m;",options:{color:"F4C77B",breakLine:true}},
    {text:"m[\"a\"] = 1;",options:{color:"E8F4F6",breakLine:true}},
    {text:"m[\"a\"] = 9;",options:{color:"E8F4F6",breakLine:true}},
    {text:"cout << m[\"a\"];",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,0.6,4.9,5.9,0.95,CARD);
  s.addText([{text:"Answer:  ",options:{bold:true,color:TEAL,fontSize:15}},{text:"7   (pop removed the 4, front is 7)",options:{color:INK,fontSize:15}}],{x:0.9,y:4.9,w:5.4,h:0.95,valign:"middle",fontFace:BODY});
  card(s,6.85,4.9,5.9,0.95,CARD);
  s.addText([{text:"Answer:  ",options:{bold:true,color:TEAL,fontSize:15}},{text:"9   (key \"a\" was overwritten)",options:{color:INK,fontSize:15}}],{x:7.15,y:4.9,w:5.4,h:0.95,valign:"middle",fontFace:BODY});
  s.addNotes("Cover the answers. Left: FIFO — pop removes the first-in (4), so front is 7. Right: a key holds ONE value; assigning m[\"a\"] again overwrites 1 with 9. Both are common gotchas (FIFO order; keys are unique). Reveal after they commit.");
}

/* ---------------- 23 — HANDS ON ---------------- */
{
  const s = slide();
  header(s, "Your Turn — Use a vector");
  card(s,0.6,1.85,6.05,4.5,WHITE);
  s.addText("Task",{x:0.95,y:2.1,w:5,h:0.45,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  s.addText(bullets([
    "Make a vector<int> of scores.",
    "Read 5 scores with a loop and push_back.",
    "Print them with a range-based for.",
    "Bonus: sort() them, then print again.",
  ],{fontSize:14.5}),{x:0.95,y:2.55,w:5.4,h:3.2,valign:"top"});
  card(s,6.85,1.85,5.9,4.5,CARD);
  s.addText("Starter",{x:7.2,y:2.05,w:5,h:0.45,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  code(s,7.2,2.55,5.25,3.6,[
    {text:"#include <vector>",options:{color:"7FD4E0",breakLine:true}},
    {text:"#include <algorithm>",options:{color:"7FD4E0",breakLine:true}},
    {text:"vector<int> scores;",options:{color:"F4C77B",breakLine:true}},
    {text:"int x;",options:{color:"F4C77B",breakLine:true}},
    {text:"// loop: cin >> x;",options:{color:"6F9BB0",breakLine:true}},
    {text:"//       scores.push_back(x);",options:{color:"6F9BB0",breakLine:false}},
  ]);
  s.addNotes("Hands-on in class; pair students without a PC. Watch for the missing #include and forgetting push_back adds to the end. vector is the one to build real fluency with. Fast finishers: use sort() then print, or find the max with a loop or *max_element.");
}

/* ---------------- NEW — HANDS ON 2 (MAP) ---------------- */
{
  const s = slide();
  header(s, "Your Turn — Word Tally with map");
  card(s,0.6,1.85,6.05,4.5,WHITE);
  s.addText("Task",{x:0.95,y:2.1,w:5,h:0.45,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  s.addText(bullets([
    "Make a map<string, int> called count.",
    "Read several words from the user in a loop.",
    "For each word: count[word]++ .",
    "Print how many times a chosen word appeared.",
  ],{fontSize:14.5}),{x:0.95,y:2.55,w:5.4,h:3.2,valign:"top"});
  card(s,6.85,1.85,5.9,4.5,CARD);
  s.addText("Starter",{x:7.2,y:2.05,w:5,h:0.45,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  code(s,7.2,2.55,5.25,3.6,[
    {text:"#include <map>",options:{color:"7FD4E0",breakLine:true}},
    {text:"map<string,int> count;",options:{color:"F4C77B",breakLine:true}},
    {text:"string w;",options:{color:"F4C77B",breakLine:true}},
    {text:"while (cin >> w) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    count[w]++;",options:{color:"F4C77B",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  s.addNotes("A second hands-on so map gets practice too, not just vector. count[w]++ tallies each word. Watch for the missing #include <map> and forgetting the ++. Fast finishers: print every word and its count with a range-based for over the map. Great real-world payoff to end on.");
}

/* ---------------- 24 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Recap — The STL");
  const items=[
    ["STL","built-in containers + tools"],
    ["vector","growable array (use this most)"],
    ["stack / queue","LIFO (plates) · FIFO (line)"],
    ["set / map","unique items · key→value"],
    ["Iterators","walk through a container"],
    ["Algorithms","sort, find, count — ready-made"],
  ];
  const cols=2, cw=5.9, ch=1.3, x0=0.6, y0=1.75, gx=0.35, gy=0.28;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.28,cy+0.35,0.6,SEA,"✓");
    s.addText(it[0],{x:cx+1.05,y:cy+0.15,w:cw-1.2,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:INK});
    s.addText(it[1],{x:cx+1.05,y:cy+0.66,w:cw-1.2,h:0.55,fontFace:BODY,fontSize:12.5,color:MUTE});
  });
  s.addNotes("Recap by asking. The takeaway: the STL gives you proven containers — pick the one that fits the job (the decision table). vector is the workhorse to actually practice. Praise them: professionals lean on the STL every day.");
}

/* ---------------- 25 — CHECKPOINT + REVIEW ---------------- */
{
  const s = slide();
  header(s, "Review & Think Deeper");
  card(s,0.6,1.6,12.15,1.15,CARD);
  badge(s,0.9,1.85,0.65,AMBER,"?",DARK);
  s.addText([
    {text:"Checkpoint:  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"How is a vector different from a plain array?",options:{color:INK,fontSize:16}},
  ],{x:1.75,y:1.6,w:10.7,h:1.15,fontFace:BODY,valign:"middle"});
  s.addText("Think deeper — discuss with a seatmate:",{x:0.7,y:2.95,w:11,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:MUTE});
  const qs=[
    "Stack (LIFO) or queue (FIFO): which fits a printer's job list? Why?",
    "Which container would you use to store contacts by name → number?",
    "Which container keeps only unique items?",
    "Why use sort() instead of writing your own sorting loop?",
    "Name a real task and the STL container you'd pick for it.",
  ];
  card(s,0.6,3.4,12.15,3.15,WHITE);
  s.addText(qs.map((q,i)=>({text:q,options:{bullet:{indent:20},breakLine:i!==qs.length-1,paraSpaceAfter:10,fontFace:BODY,fontSize:15,color:INK}})),
    {x:1.0,y:3.65,w:11.4,h:2.7,valign:"top"});
  s.addNotes("Checkpoint first (vector grows/shrinks; array is fixed). The questions are the CLO 3 identify skill in action: match a container to a job (queue for printer, map for contacts, set for unique). Q5 lets them invent one. Reward reasoning.");
}

/* ---------------- 26 — COURSE WRAP-UP ---------------- */
{
  const s = slide();
  header(s, "Look How Far You've Come");
  const blocks=[
    ["Foundations","Computer & IPO, C++, variables, I/O, operators, strings",TEAL],
    ["Logic & Flow","Conditionals, functions, loops",SEA],
    ["Data","Arrays, pointers, structs & enums",AMBER],
    ["Objects & Tools","OOP, constructors, encapsulation, the STL",TEAL],
  ];
  const cols=2, cw=5.9, ch=1.75, x0=0.6, y0=1.75, gx=0.35, gy=0.3;
  blocks.forEach((r,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.35,cy+0.5,0.75,r[2],String(i+1),i===2?DARK:WHITE);
    s.addText(r[0],{x:cx+1.3,y:cy+0.3,w:cw-1.5,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:INK});
    s.addText(r[1],{x:cx+1.3,y:cy+0.82,w:cw-1.5,h:0.85,fontFace:BODY,fontSize:13,color:MUTE,valign:"top"});
  });
  s.addText("From \"what is a computer?\" to writing real programs with objects and the STL. That's a full semester of growth.",
    {x:0.6,y:5.5,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL,align:"center"});
  s.addNotes("Celebrate the journey. Walk each block and name a highlight. This cohort started at Low Preparedness and has built a real foundation. Genuine pride here matters — many doubted they could code at all in Week 1. Point out how much they can now do.");
}

/* ---------------- 27 — FINAL HEADS-UP ---------------- */
{
  const s = slide(true);
  s.addText("Final Examination Ahead",{x:0.8,y:1.3,w:11.7,h:0.9,fontFace:HEAD,fontSize:36,bold:true,color:WHITE});
  s.addText("It covers the whole course. You've practiced all of it — you're ready.",{x:0.82,y:2.25,w:11.7,h:0.5,fontFace:BODY,fontSize:18,italic:true,color:"CFE9EC"});
  card(s,0.8,2.95,5.85,3.3,"0C384A");
  s.addText("What to review",{x:1.1,y:3.15,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"C++ structure, variables, I/O, operators\n",options:{fontSize:13.5,color:"E8F4F6",breakLine:true,paraSpaceAfter:6}},
    {text:"Conditionals, functions, loops\n",options:{fontSize:13.5,color:"E8F4F6",breakLine:true,paraSpaceAfter:6}},
    {text:"Arrays, pointers, structs, enums\n",options:{fontSize:13.5,color:"E8F4F6",breakLine:true,paraSpaceAfter:6}},
    {text:"OOP basics and the STL idea",options:{fontSize:13.5,color:"E8F4F6"}},
  ],{x:1.1,y:3.6,w:5.3,h:2.5,fontFace:BODY,valign:"top"});
  card(s,6.95,2.95,5.55,3.3,"0C384A");
  s.addText("How to prepare",{x:7.25,y:3.15,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:SEA});
  s.addText([
    {text:"Re-read the recap slides each week\n",options:{fontSize:13.5,color:"E8F4F6",breakLine:true,paraSpaceAfter:6}},
    {text:"Practice tracing small programs by hand\n",options:{fontSize:13.5,color:"E8F4F6",breakLine:true,paraSpaceAfter:6}},
    {text:"Redo the checkpoint questions\n",options:{fontSize:13.5,color:"E8F4F6",breakLine:true,paraSpaceAfter:6}},
    {text:"Rest well — and thank you for a great semester!",options:{fontSize:13.5,italic:true,color:"9FD9DD"}},
  ],{x:7.25,y:3.6,w:5.0,h:2.5,fontFace:BODY,valign:"top"});
  s.addNotes("Close warmly. The final covers everything, but everything was practiced together — say that plainly to ease anxiety. Tracing by hand needs no PC, which suits students without laptops. End with genuine thanks and encouragement; this group came a long way from a low-prep start.");
}

p.writeFile({ fileName: "/sessions/magical-cool-shannon/mnt/outputs/Week17-18_STL_and_Data_Structures.pptx" }).then(f=>console.log("WROTE", f, "slides:", n));
