const pptxgen = require("pptxgenjs");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "ITC 12";
p.title = "Computer Programming 1 - Week 9";

const DARK = "04293A", TEAL = "046E8F", SEA = "0F9D9D", AMBER = "F4A81D";
const INK = "1F3540", MUTE = "6A7C84", WHITE = "FFFFFF";
const CARD = "F2F8F9", LINEC = "D8E6EA", CODEBG = "062A3A", RED = "C0392B", REDBG = "FBEEEC", REDINK = "92392B", GREEN = "1E7B4F";
const HEAD = "Cambria", BODY = "Calibri", MONO = "Courier New";
const WK = "W9";

let n = 0;
function slide(dark) {
  n++;
  const s = p.addSlide();
  s.background = { color: dark ? DARK : WHITE };
  if (!dark) {
    s.addText("ITC 12 · Computer Programming 1 · Week 9", { x:0.5, y:7.08, w:8, h:0.3, fontFace:BODY, fontSize:9, color:MUTE });
    s.addText(String(n), { x:12.5, y:7.08, w:0.4, h:0.3, fontFace:BODY, fontSize:9, color:MUTE, align:"right" });
  }
  return s;
}
function header(s, title) {
  s.addText(title, { x:0.55, y:0.32, w:10.6, h:0.95, fontFace:HEAD, fontSize:29, bold:true, color:TEAL, valign:"middle" });
  s.addShape("ellipse", { x:12.15, y:0.45, w:0.75, h:0.75, fill:{color:SEA} });
  s.addText(WK, { x:12.15, y:0.45, w:0.75, h:0.75, align:"center", valign:"middle", fontSize:14, bold:true, color:WHITE, fontFace:BODY });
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
  s.addText(title, { x:1.95, y:2.55, w:10.5, h:1.1, fontFace:HEAD, fontSize:38, bold:true, color:WHITE, valign:"middle" });
  if (sub) s.addText(sub, { x:1.97, y:3.7, w:10.5, h:0.6, fontFace:BODY, fontSize:16, italic:true, color:"9FD9DD" });
  return s;
}
function bullets(items, opts) {
  return items.map((t,i)=>({ text:t, options:Object.assign({ bullet:{indent:14}, breakLine:true, paraSpaceAfter:8, fontFace:BODY, fontSize:16, color:INK }, opts||{}, i===items.length-1?{breakLine:false}:{}) }));
}
// array-box diagram: values array, colors index labels
function arrayBoxes(s, x, y, vals, boxW, showIndex, highlight) {
  vals.forEach((v,i)=>{
    const bx=x+i*boxW;
    const hl = (highlight!==undefined && highlight===i);
    s.addShape("rect",{x:bx,y,w:boxW,h:0.9,fill:{color:hl?SEA:WHITE},line:{color:hl?SEA:TEAL,width:hl?2:1.25}});
    s.addText(String(v),{x:bx,y,w:boxW,h:0.9,align:"center",valign:"middle",fontFace:MONO,fontSize:17,bold:true,color:hl?WHITE:INK});
    if (showIndex) s.addText("["+i+"]",{x:bx,y:y+0.95,w:boxW,h:0.4,align:"center",fontFace:MONO,fontSize:14,bold:true,color:AMBER});
  });
}

/* ---------------- 1 — TITLE ---------------- */
{
  const s = slide(true);
  s.addText("COMPUTER PROGRAMMING 1", { x:0.8, y:1.5, w:11.7, h:0.6, fontFace:BODY, fontSize:18, color:SEA, charSpacing:3 });
  s.addText("Arrays", { x:0.8, y:2.05, w:11.7, h:1.3, fontFace:HEAD, fontSize:52, bold:true, color:WHITE });
  s.addText("Week 9 — Store many related values in one variable",
    { x:0.82, y:3.45, w:11.7, h:0.6, fontFace:BODY, fontSize:18, italic:true, color:"CFE9EC" });
  badge(s, 0.85, 4.65, 0.55, AMBER, "9", DARK);
  s.addText("One name, many boxes — then let a loop walk through them all.",
    { x:1.55, y:4.65, w:10.8, h:0.55, fontFace:BODY, fontSize:15, color:"9FD9DD", valign:"middle" });
  s.addText("Southland College · School of Engineering, Computer Studies and Architecture",
    { x:0.82, y:6.6, w:11.7, h:0.4, fontFace:BODY, fontSize:12, color:"7FB6BC" });
  s.addNotes("INSTRUCTOR NOTE (cohort): Arrays lean on two weak spots — zero-based indexing and loop logic. Go slow with the index diagram and always pair arrays with loops via a trace. This week maps to CLO 3: the key skill is recognizing WHEN a problem needs an array (many related values). Open with the 40-scores problem from last week.");
}

/* ---------------- 2 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Last Meeting — Quick Recap");
  const items=[
    ["Loop","repeat a block while true"],
    ["3 parts","start · condition · update"],
    ["for","best when the count is known"],
    ["Accumulator","total += … to add things up"],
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
    {text:"To store 40 test scores, would you make 40 variables (score1…score40)? There's a much better way — that's today.",options:{color:INK,fontSize:16}},
  ],{x:1.85,y:4.95,w:10.6,h:1.4,fontFace:BODY,valign:"middle"});
  s.addNotes("Loops set up arrays perfectly. Recall the accumulator — we'll reuse it to sum an array. The 40-scores warm-up motivates arrays: one variable for many values, walked by a loop.");
}

/* ---------------- 3 — OBJECTIVES ---------------- */
{
  const s = slide();
  header(s, "Today's Learning Objectives");
  card(s,0.6,1.7,7.7,4.9,WHITE);
  s.addText("By the end of this meeting, you will be able to:", {x:0.95,y:1.95,w:7,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  const objs=[
    "Explain what an array is and why programs use them.",
    "Declare, initialize, and access array elements by index.",
    "Use a loop to process every element in an array.",
    "Identify when an array is the right construct for a problem.",
    "Compute a sum, average, and maximum from an array.",
    "Recognize a 2D array as a grid of rows and columns.",
  ];
  s.addText(bullets(objs,{fontSize:15,color:INK,paraSpaceAfter:9}), {x:0.95,y:2.5,w:7,h:3.9,valign:"top"});
  card(s,8.6,1.7,4.2,4.9,CARD);
  s.addText("Curriculum Alignment",{x:8.9,y:1.95,w:3.6,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  badge(s,8.9,2.55,0.7,AMBER,"CLO 3",DARK);
  s.addText([
    {text:"CLO 3\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Identify the inputs, processes, outputs, and appropriate C++ constructs to solve basic problems.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:9.75,y:2.5,w:2.85,h:1.6,valign:"top",fontFace:BODY});
  s.addText([
    {text:"Week 9 ILO\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Identify the inputs, processes, and outputs for which arrays are the right construct to store and process related data.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:8.9,y:4.35,w:3.7,h:2.0,valign:"top",fontFace:BODY});
  s.addNotes("Note this week is CLO 3 — 'Identify'. Objective 4 is the heart: knowing WHEN to reach for an array. It's not just how arrays work, but recognizing the many-related-values situation that calls for one.");
}

/* ---------------- 4 — THE PROBLEM ---------------- */
{
  const s = slide();
  header(s, "The Problem: Many Related Values");
  card(s,0.6,1.85,6.5,4.4,REDBG);
  s.addText("Without an array",{x:0.95,y:2.1,w:5.5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:RED});
  code(s,0.95,2.55,5.9,2.5,[
    {text:"int score1 = 90;",options:{color:"F6A5A0",breakLine:true}},
    {text:"int score2 = 85;",options:{color:"F6A5A0",breakLine:true}},
    {text:"int score3 = 70;",options:{color:"F6A5A0",breakLine:true}},
    {text:"// ... score40 = ...",options:{color:"F6A5A0",breakLine:false}},
  ]);
  s.addText("40 separate names. You can't loop over them, and the code is a mess.",
    {x:0.95,y:5.25,w:5.9,h:0.9,fontFace:BODY,fontSize:13.5,color:REDINK,valign:"top"});
  card(s,7.35,1.85,5.4,4.4,CARD);
  s.addText("With an array",{x:7.65,y:2.1,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:TEAL});
  code(s,7.65,2.55,4.8,1.3,[
    {text:"int score[40];",options:{color:"F4C77B",breakLine:true}},
    {text:"// one name, 40 boxes",options:{color:"6F9BB0",breakLine:false}},
  ]);
  s.addText("One variable holds all 40 values, and a loop can visit every one.",
    {x:7.65,y:4.0,w:4.8,h:1.2,fontFace:BODY,fontSize:14,italic:true,color:MUTE,valign:"top"});
  s.addNotes("Feel the pain first: 40 separate variables can't be looped and clutter everything. An array gives ONE name for the whole collection — and because they're numbered, a loop can walk through them. That pairing (array + loop) is the whole point.");
}

/* ---------------- 5 — DIVIDER: WHAT IS AN ARRAY ---------------- */
divider("What is an Array?", "01", "A row of numbered boxes under one name").addNotes(
  "Analogy: an egg tray, or lockers in a hallway — same container, numbered slots. Set that image before the syntax.");

/* ---------------- 6 — WHAT IS AN ARRAY ---------------- */
{
  const s = slide();
  header(s, "What is an Array?");
  card(s,0.6,1.8,6.0,4.5,WHITE);
  s.addText("An array is a single variable that holds many values of the SAME type, in a numbered row.",
    {x:0.95,y:2.1,w:5.3,h:1.5,fontFace:BODY,fontSize:19,color:INK,valign:"top"});
  s.addText("Each value is an element. Each element has a position number called an index.",
    {x:0.95,y:3.7,w:5.3,h:1.4,fontFace:BODY,fontSize:16,color:MUTE,valign:"top"});
  card(s,6.95,1.8,5.8,4.5,CARD);
  s.addText("Analogy: a row of lockers",{x:7.3,y:2.05,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText("One locker unit (the array) has many numbered doors (the elements). Locker #0, #1, #2… Each holds one item, and you find any item by its number.",
    {x:7.3,y:2.65,w:5.1,h:2.2,fontFace:BODY,fontSize:15,color:MUTE,valign:"top"});
  arrayBoxes(s, 7.3, 5.0, [90,85,70,95], 1.2, true);
  s.addNotes("Row of lockers is the anchor image: one unit, many numbered doors, each holding one thing of the same kind. 'Element' = one value; 'index' = its slot number. Point at the boxes: same type (int), numbered 0,1,2,3.");
}

/* ---------------- 7 — DECLARING ---------------- */
{
  const s = slide();
  header(s, "Declaring an Array");
  code(s,0.6,1.85,7.6,1.5,[
    {text:"int score[5];",options:{color:"F4C77B",breakLine:true}},
    {text:"string names[3];",options:{color:"F4C77B",breakLine:false}},
  ]);
  card(s,8.45,1.85,4.3,1.5,CARD);
  s.addText("Pattern",{x:8.75,y:2.0,w:3.7,h:0.35,fontFace:BODY,fontSize:13,bold:true,color:TEAL});
  s.addText("type  name [ size ] ;",{x:8.75,y:2.4,w:3.7,h:0.5,fontFace:MONO,fontSize:15,bold:true,color:INK});
  s.addText([
    {text:"int score[5];",options:{fontFace:MONO,fontSize:15,bold:true,color:TEAL}},
    {text:"  makes 5 int boxes, all under the name ",options:{fontFace:BODY,fontSize:15,color:INK}},
    {text:"score",options:{fontFace:MONO,fontSize:15,color:INK}},
    {text:".",options:{fontFace:BODY,fontSize:15,color:INK}},
  ],{x:0.6,y:3.7,w:12,h:0.5,valign:"top"});
  s.addText("The size (how many boxes) is fixed when you declare it — choose it ahead of time.",
    {x:0.6,y:4.4,w:12,h:0.5,fontFace:BODY,fontSize:15,color:MUTE});
  arrayBoxes(s, 3.6, 5.15, ["?","?","?","?","?"], 1.2, true);
  s.addText("A brand-new array has empty (garbage) boxes until you fill them.",
    {x:0.6,y:6.5,w:12,h:0.4,fontFace:BODY,fontSize:13,italic:true,color:TEAL,align:"center"});
  s.addNotes("Read the pattern: type, name, [size], semicolon. The size is fixed at declaration — an important limit. A fresh array holds unknown 'garbage' values until filled; that's why we initialize or read values in.");
}

/* ---------------- 8 — INITIALIZING ---------------- */
{
  const s = slide();
  header(s, "Filling an Array with Values");
  code(s,0.6,1.85,7.6,1.4,[
    {text:"int score[5] = {90, 85, 70, 95, 88};",options:{color:"F4C77B",breakLine:false}},
  ]);
  s.addText("List the starting values inside { }, separated by commas.",
    {x:0.6,y:3.4,w:12,h:0.4,fontFace:BODY,fontSize:16,color:INK});
  arrayBoxes(s, 3.55, 4.0, [90,85,70,95,88], 1.2, true);
  s.addText("The first value goes into index [0], the next into [1], and so on.",
    {x:0.6,y:5.6,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL,align:"center"});
  s.addNotes("Curly-brace initialization lists the values in order. Point at each box lining up with each value: 90 into [0], 85 into [1]… Reinforce that indexing starts at 0 — the first value is at [0], not [1].");
}

/* ---------------- 9 — INDEX ---------------- */
{
  const s = slide();
  header(s, "Reaching an Element by Index");
  card(s,0.6,1.32,12.15,0.62,CARD);
  s.addText([
    {text:"Index  ",options:{bold:true,color:TEAL,fontSize:15}},
    {text:"— the position number of an element in an array. Indexes start at 0, so the first element is at index 0.",options:{color:INK,fontSize:15}},
  ],{x:1.0,y:1.32,w:11.4,h:0.62,fontFace:BODY,valign:"middle"});
  arrayBoxes(s, 3.55, 2.15, [90,85,70,95,88], 1.2, true, 2);
  code(s,0.6,3.7,7.6,1.6,[
    {text:"cout << score[0];  ",options:{color:"E8F4F6"}},{text:"// 90 (first)",options:{color:"6F9BB0",breakLine:true}},
    {text:"cout << score[2];  ",options:{color:"E8F4F6"}},{text:"// 70 (third)",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,8.45,3.7,4.3,1.6,REDBG);
  s.addText("Counting starts at 0",{x:8.75,y:3.85,w:3.8,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:RED});
  s.addText("5 boxes → valid indexes are 0, 1, 2, 3, 4.  The LAST index is size − 1.",
    {x:8.75,y:4.25,w:3.8,h:1.0,fontFace:BODY,fontSize:13.5,color:REDINK,valign:"top"});
  s.addText("score[2] means \"the box at position 2\" — which is the THIRD value (70).",
    {x:0.6,y:5.6,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL,align:"center"});
  s.addNotes("Zero-based indexing again — the same idea as string positions in Week 4. The highlighted box [2] holds 70 (the THIRD value). Hammer 'last index = size − 1' now; it prevents the out-of-bounds bug we cover later. Point at the diagram constantly.");
}

/* ---------------- 10 — CHANGING ---------------- */
{
  const s = slide();
  header(s, "Changing an Element");
  code(s,0.6,1.9,7.6,1.6,[
    {text:"score[1] = 100;   ",options:{color:"F4C77B"}},{text:"// update box [1]",options:{color:"6F9BB0",breakLine:true}},
    {text:"score[4] = score[4] + 2;",options:{color:"F4C77B",breakLine:false}},
  ]);
  s.addText("An element behaves just like a normal variable — read it, or assign a new value.",
    {x:0.6,y:3.6,w:12,h:0.4,fontFace:BODY,fontSize:16,color:INK});
  arrayBoxes(s, 3.55, 4.15, [90,100,70,95,90], 1.2, true, 1);
  s.addText("After score[1] = 100, the second box now holds 100.",
    {x:0.6,y:5.75,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL,align:"center"});
  s.addNotes("Each element is a full variable you can read or overwrite. score[1] = 100 replaces the second box's value. Show the highlighted box changed to 100. This is how programs update one record among many.");
}

/* ---------------- 11 — DIVIDER: ARRAYS + LOOPS ---------------- */
divider("Arrays + Loops", "02", "The perfect team — visit every element").addNotes(
  "This is why we did loops last week. A loop's counter is a perfect index. This pairing is the heart of arrays.");

/* ---------------- 12 — LOOP THROUGH ---------------- */
{
  const s = slide();
  header(s, "Looping Through an Array");
  code(s,0.6,1.9,6.6,2.4,[
    {text:"int score[5] = {90,85,70,95,88};",options:{color:"F4C77B",breakLine:true}},
    {text:"for (int i = 0; i < 5; i++) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << score[i] << \" \";",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,7.35,1.9,5.4,2.4,DARK);
  s.addText("Output",{x:7.65,y:2.1,w:5,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:SEA});
  s.addShape("rect",{x:7.65,y:2.6,w:4.8,h:1.4,fill:{color:"000000"}});
  s.addText("90 85 70 95 88",{x:7.85,y:2.75,w:4.4,h:1.1,fontFace:MONO,fontSize:15,color:"5AE68A",valign:"top"});
  card(s,0.6,4.6,12.15,1.3,CARD);
  s.addText([
    {text:"The counter i is the index.  ",options:{bold:true,color:TEAL,fontSize:15}},
    {text:"i goes 0, 1, 2, 3, 4 — so score[i] visits every element in turn. Note the condition is  i < 5  (not i <= 5).",options:{color:INK,fontSize:15}},
  ],{x:1.0,y:4.6,w:11.4,h:1.3,fontFace:BODY,valign:"middle"});
  s.addNotes("The big reveal: the loop counter i doubles as the array index. i runs 0..4, score[i] touches each box. Stress i < 5 (not <= 5) because valid indexes stop at 4 — using <= 5 causes the out-of-bounds bug. Trace it: i=0 prints score[0], etc.");
}

/* ---------------- 13 — FILL WITH CIN ---------------- */
{
  const s = slide();
  header(s, "Filling an Array from the User");
  code(s,0.6,1.9,7.4,2.6,[
    {text:"int score[5];",options:{color:"F4C77B",breakLine:true}},
    {text:"for (int i = 0; i < 5; i++) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << \"Score \" << i+1 << \": \";",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cin >> score[i];",options:{color:"F4C77B",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,7.95,1.9,4.8,2.6,CARD);
  s.addText("Read many, store many",{x:8.25,y:2.1,w:4.3,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText("One loop reads 5 values from the user and drops each into its own box. Change 5 to 50 — same code.",
    {x:8.25,y:2.6,w:4.3,h:1.8,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  s.addText("cin >> score[i]  puts the typed value straight into element i.",
    {x:0.6,y:4.85,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("Combine cin (Week 3) with the loop-as-index idea: read a value into each box. i+1 in the prompt just shows a human-friendly 'Score 1..5' while the index stays 0..4. Scales effortlessly — the same loop reads 5 or 500.");
}

/* ---------------- 14 — DIVIDER: TASKS ---------------- */
divider("Common Array Tasks", "03", "Sum, average, and finding the highest").addNotes(
  "These three tasks cover most beginner array work and reuse the accumulator from loops.");

/* ---------------- 15 — SUM & AVERAGE ---------------- */
{
  const s = slide();
  header(s, "Sum and Average");
  code(s,0.6,1.9,7.4,3.2,[
    {text:"int score[5] = {90,85,70,95,88};",options:{color:"F4C77B",breakLine:true}},
    {text:"int total = 0;",options:{color:"F4C77B",breakLine:true}},
    {text:"for (int i = 0; i < 5; i++) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    total += score[i];",options:{color:"F4C77B",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:true}},
    {text:"double avg = total / 5.0;",options:{color:"F4C77B",breakLine:false}},
  ]);
  card(s,7.95,1.9,4.8,3.2,CARD);
  s.addText("Reusing the accumulator",{x:8.25,y:2.1,w:4.3,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"total grows by each score:\n",options:{fontSize:13.5,color:INK,breakLine:true,paraSpaceAfter:4}},
    {text:"90 →175 →245 →340 →428\n\n",options:{fontFace:MONO,fontSize:13,color:GREEN,breakLine:true}},
    {text:"avg = 428 / 5.0 = 85.6\n",options:{fontSize:13.5,color:INK,breakLine:true,paraSpaceAfter:4}},
    {text:"(use 5.0 for a decimal!)",options:{fontSize:12.5,italic:true,color:MUTE}},
  ],{x:8.25,y:2.55,w:4.3,h:2.5,fontFace:BODY,valign:"top"});
  s.addText("Same accumulator pattern from loops — now adding array elements.",
    {x:0.6,y:5.4,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("Directly reuse last week's accumulator: total starts at 0, adds each element. Then average = total / 5.0. Remind them of integer division from Week 3 — use 5.0 (a decimal) or the average loses its fraction. Connects three lessons at once.");
}

/* ---------------- 16 — FIND MAX ---------------- */
{
  const s = slide();
  header(s, "Finding the Highest Value");
  code(s,0.6,1.9,7.4,3.2,[
    {text:"int score[5] = {90,85,70,95,88};",options:{color:"F4C77B",breakLine:true}},
    {text:"int max = score[0];",options:{color:"F4C77B",breakLine:true}},
    {text:"for (int i = 1; i < 5; i++) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    if (score[i] > max)",options:{color:"E8F4F6",breakLine:true}},
    {text:"        max = score[i];",options:{color:"F4C77B",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,7.95,1.9,4.8,3.2,CARD);
  s.addText("The idea",{x:8.25,y:2.1,w:4.3,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"Assume the first is the biggest.\n\n",options:{fontSize:14,color:INK,breakLine:true}},
    {text:"Walk the rest; whenever you find a bigger one, remember it.\n\n",options:{fontSize:14,color:INK,breakLine:true}},
    {text:"Ends with max = 95.",options:{fontSize:14,bold:true,color:GREEN}},
  ],{x:8.25,y:2.55,w:4.3,h:2.5,fontFace:BODY,valign:"top"});
  s.addText("Combines an array, a loop, and an if — everything so far, working together.",
    {x:0.6,y:5.4,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("The 'keep the best so far' pattern: start max at the first element, then update whenever a bigger one appears. This unites array + loop + if. Trace it briefly: 95 beats the running max at index 3. Same pattern finds a minimum (flip the >).");
}

/* ---------------- 16b — DIVIDER: 2D ARRAYS ---------------- */
divider("Multidimensional Arrays", "04", "Grids with rows and columns").addNotes(
  "So far our arrays were a single row. Some data is naturally a GRID — a seating chart, a chessboard, a spreadsheet. That's a 2D array.");

/* ---------------- 16c — WHAT IS A 2D ARRAY ---------------- */
{
  const s = slide();
  header(s, "2D Arrays — a Grid of Values");
  s.addText("A 2D array is an array of arrays — a grid with rows and columns, like a table.",
    {x:0.6,y:1.55,w:12,h:0.45,fontFace:BODY,fontSize:16,color:INK});
  code(s,0.6,2.15,6.6,3.1,[
    {text:"int grid[2][3];   ",options:{color:"F4C77B"}},{text:"// 2 rows, 3 cols",options:{color:"6F9BB0",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"int grid[2][3] = {",options:{color:"F4C77B",breakLine:true}},
    {text:"    {1, 2, 3},",options:{color:"F4C77B",breakLine:true}},
    {text:"    {4, 5, 6}",options:{color:"F4C77B",breakLine:true}},
    {text:"};",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << grid[1][2];  ",options:{color:"E8F4F6"}},{text:"// 6",options:{color:"6F9BB0",breakLine:false}},
  ]);
  // grid diagram
  const gx=8.15, gy=2.85, cw2=1.35, ch2=0.85;
  ["col 0","col 1","col 2"].forEach((c,j)=>s.addText(c,{x:gx+j*cw2,y:gy-0.45,w:cw2,h:0.4,align:"center",fontFace:BODY,fontSize:11,bold:true,color:MUTE}));
  const vals=[[1,2,3],[4,5,6]];
  vals.forEach((row,r)=>{
    s.addText("row "+r,{x:gx-1.15,y:gy+r*ch2,w:1.0,h:ch2,align:"right",valign:"middle",fontFace:BODY,fontSize:11,bold:true,color:MUTE});
    row.forEach((v,c)=>{
      const hl=(r===1&&c===2);
      s.addShape("rect",{x:gx+c*cw2,y:gy+r*ch2,w:cw2,h:ch2,fill:{color:hl?SEA:WHITE},line:{color:hl?SEA:TEAL,width:hl?2:1.25}});
      s.addText(String(v),{x:gx+c*cw2,y:gy+r*ch2,w:cw2,h:ch2,align:"center",valign:"middle",fontFace:MONO,fontSize:16,bold:true,color:hl?WHITE:INK});
    });
  });
  s.addText("Two indexes:  grid[row][column].  grid[1][2] is row 1, column 2 → 6.",
    {x:0.6,y:5.55,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL,align:"center"});
  s.addNotes("Analogy: a spreadsheet or a classroom seating chart — you find a seat by ROW and COLUMN. Two indexes now: [row][column]. Point at the highlighted cell grid[1][2] = 6 (row 1, col 2 — both counting from 0). Initialization uses braces-within-braces, one inner { } per row.");
}

/* ---------------- 16d — NESTED LOOPS ---------------- */
{
  const s = slide();
  header(s, "Walking a 2D Array");
  code(s,0.6,1.9,7.4,3.4,[
    {text:"for (int r = 0; r < 2; r++) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    for (int c = 0; c < 3; c++) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"        cout << grid[r][c] << \" \";",options:{color:"E8F4F6",breakLine:true}},
    {text:"    }",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << endl;",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.15,1.9,4.6,2.0,DARK);
  s.addText("Output",{x:8.45,y:2.1,w:4,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:SEA});
  s.addShape("rect",{x:8.45,y:2.55,w:4.0,h:1.2,fill:{color:"000000"}});
  s.addText("1 2 3\n4 5 6",{x:8.65,y:2.68,w:3.6,h:1.0,fontFace:MONO,fontSize:15,color:"5AE68A",valign:"top"});
  card(s,8.15,4.05,4.6,1.25,CARD);
  s.addText([
    {text:"Two loops:  ",options:{bold:true,color:TEAL,fontSize:14}},
    {text:"outer = rows, inner = columns.",options:{color:INK,fontSize:14}},
  ],{x:8.45,y:4.05,w:4.0,h:1.25,fontFace:BODY,valign:"middle"});
  s.addText("For each row, the inner loop visits every column — that's why we use a loop INSIDE a loop.",
    {x:0.6,y:5.6,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("A 2D array needs TWO loops: the outer picks the row, the inner walks that row's columns. Trace it: r=0 prints 1 2 3 then a new line, r=1 prints 4 5 6. The endl after the inner loop moves to the next row. This 'loop inside a loop' is the standard way to process a grid — keep it slow for this cohort.");
}

/* ---------------- 17 — WHEN TO USE (CLO3) ---------------- */
{
  const s = slide();
  header(s, "When Should You Use an Array?");
  card(s,0.6,1.8,12.15,1.35,CARD);
  s.addText([
    {text:"Reach for an array when a problem has MANY values of the same kind that belong together — and you'll process them as a group.",options:{fontSize:17,bold:true,color:INK}},
  ],{x:1.0,y:1.8,w:11.4,h:1.35,fontFace:BODY,valign:"middle"});
  const steps=[["Input","read many related values","cin into score[i]"],["Process","loop over them as a group","sum, average, max"],["Output","report the result","print the highest"]];
  steps.forEach((r,i)=>{
    const cx=0.6+i*4.15;
    card(s,cx,3.45,3.85,2.5,i===1?CARD:WHITE);
    badge(s,cx+1.5,3.7,0.8,[TEAL,SEA,AMBER][i],r[0][0],i===2?DARK:WHITE);
    s.addText(r[0],{x:cx+0.2,y:4.6,w:3.45,h:0.45,fontFace:BODY,fontSize:17,bold:true,color:INK,align:"center"});
    s.addText(r[1],{x:cx+0.3,y:5.05,w:3.25,h:0.5,fontFace:BODY,fontSize:13,color:INK,align:"center",valign:"top"});
    s.addText(r[2],{x:cx+0.3,y:5.5,w:3.25,h:0.4,fontFace:MONO,fontSize:12.5,color:TEAL,align:"center"});
  });
  s.addNotes("This is the CLO 3 slide — IDENTIFYING when an array fits. Signal words: 'many', 'a list of', 'all the', 'each of the N…'. Map to IPO: input many values, process as a group with a loop, output a result. Ask the class: which of these needs an array — one age, or 30 ages? A password, or all quiz scores?");
}

/* ---------------- 18 — OUT OF BOUNDS ---------------- */
{
  const s = slide();
  header(s, "Danger: Going Out of Bounds");
  card(s,0.6,1.9,6.0,4.3,REDBG);
  s.addText("Past the last box",{x:0.95,y:2.1,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:RED});
  code(s,0.95,2.55,5.1,1.7,[
    {text:"int a[5];   ",options:{color:"F6A5A0"}},{text:"// indexes 0..4",options:{color:"F6A5A0",breakLine:true}},
    {text:"a[5] = 10;  ",options:{color:"F6A5A0"}},{text:"// OUT of bounds!",options:{color:"F6A5A0",breakLine:false}},
  ]);
  s.addText("There is no box [5]. C++ won't warn you — it may crash or corrupt other data.",
    {x:0.95,y:4.4,w:5.1,h:1.4,fontFace:BODY,fontSize:13.5,color:REDINK,valign:"top"});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("Stay safe",{x:7.3,y:2.1,w:5,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  s.addText(bullets([
    "Valid indexes are 0 to size − 1.",
    "In loops, use  i < size  (not i <= size).",
    "A size-5 array's last index is 4.",
  ],{fontSize:15,color:INK}),{x:7.3,y:2.7,w:5.1,h:2.6,valign:"top"});
  s.addText("Off-by-one is the #1 array bug — always double-check the last index.",
    {x:7.3,y:5.4,w:5.1,h:0.5,fontFace:BODY,fontSize:12.5,italic:true,color:MUTE});
  s.addNotes("The most dangerous array bug: reaching a box that doesn't exist. C++ gives no safety net — it may run, crash, or silently damage memory. The rule: valid indexes are 0..size-1, and loops use i < size. This is the off-by-one trap from loops, now with real consequences.");
}

/* ---------------- 19 — COMMON MISTAKES ---------------- */
{
  const s = slide();
  header(s, "Common Mistakes to Avoid");
  const rows=[["Thinking score[1] is the first","First element is score[0]"],["Loop uses i <= size","Use i < size (stops at size−1)"],["Reading a[5] in a size-5 array","Last valid index is 4"],["Wrong type in one array","All elements must be the same type"]];
  s.addText("Wrong",{x:1.9,y:1.75,w:4.5,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:RED});
  s.addText("Fix",{x:8.1,y:1.75,w:4.5,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  rows.forEach((r,i)=>{
    const cy=2.25+i*1.02;
    card(s,0.6,cy,6.1,0.85,REDBG);
    s.addText(r[0],{x:0.95,y:cy,w:5.5,h:0.85,fontFace:BODY,fontSize:14,color:REDINK,valign:"middle"});
    s.addText("→",{x:6.75,y:cy,w:0.55,h:0.85,fontFace:BODY,fontSize:22,bold:true,color:AMBER,align:"center",valign:"middle"});
    card(s,7.35,cy,5.4,0.85,CARD);
    s.addText(r[1],{x:7.65,y:cy,w:4.8,h:0.85,fontFace:BODY,fontSize:14,color:INK,valign:"middle"});
  });
  s.addNotes("The top three are all the same root cause: forgetting indexes start at 0 and end at size−1. The loop condition i < size is the safe habit. Match a stuck student's bug to a row so they self-diagnose.");
}

/* ---------------- 20 — PREDICT ---------------- */
{
  const s = slide();
  header(s, "Predict the Output");
  s.addText("Trace each by hand. What prints?",{x:0.6,y:1.6,w:12,h:0.4,fontFace:BODY,fontSize:15,color:INK});
  code(s,0.6,2.15,5.9,2.6,[
    {text:"int a[4] = {3,6,9,12};",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << a[0] + a[3];",options:{color:"E8F4F6",breakLine:false}},
  ]);
  code(s,6.85,2.15,5.9,2.6,[
    {text:"int a[3] = {5,10,15};",options:{color:"F4C77B",breakLine:true}},
    {text:"int t = 0;",options:{color:"F4C77B",breakLine:true}},
    {text:"for (int i=0; i<3; i++)",options:{color:"E8F4F6",breakLine:true}},
    {text:"    t += a[i];",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << t;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,0.6,4.9,5.9,0.95,CARD);
  s.addText([{text:"Answer:  ",options:{bold:true,color:TEAL,fontSize:15}},{text:"15   (3 + 12)",options:{color:INK,fontSize:15}}],{x:0.9,y:4.9,w:5.4,h:0.95,valign:"middle",fontFace:BODY});
  card(s,6.85,4.9,5.9,0.95,CARD);
  s.addText([{text:"Answer:  ",options:{bold:true,color:TEAL,fontSize:15}},{text:"30   (5 + 10 + 15)",options:{color:INK,fontSize:15}}],{x:7.15,y:4.9,w:5.4,h:0.95,valign:"middle",fontFace:BODY});
  s.addNotes("Cover the answers first. Left one checks index reading: a[0]=3, a[3]=12 → 15 (note a[3] is the LAST of a size-4 array). Right one is the sum pattern → 30. Both need a hand-trace with the box picture. Reveal after they commit.");
}

/* ---------------- 21 — HANDS ON ---------------- */
{
  const s = slide();
  header(s, "Your Turn — Quiz Scores");
  card(s,0.6,1.85,6.05,4.5,WHITE);
  s.addText("Task",{x:0.95,y:2.1,w:5,h:0.45,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  s.addText(bullets([
    "Make an array of 5 quiz scores.",
    "Use a loop to read them from the user.",
    "Print all the scores back.",
    "Show the total and the average.",
  ],{fontSize:14.5}),{x:0.95,y:2.55,w:5.4,h:3.2,valign:"top"});
  card(s,6.85,1.85,5.9,4.5,CARD);
  s.addText("Starter",{x:7.2,y:2.05,w:5,h:0.45,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  code(s,7.2,2.55,5.25,3.5,[
    {text:"int score[5];",options:{color:"F4C77B",breakLine:true}},
    {text:"int total = 0;",options:{color:"F4C77B",breakLine:true}},
    {text:"for (int i=0; i<5; i++) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cin >> score[i];",options:{color:"F4C77B",breakLine:true}},
    {text:"    total += score[i];",options:{color:"F4C77B",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  s.addNotes("Hands-on in class; pair students without a PC. Watch for i <= 5 (out of bounds), forgetting total = 0, and integer division on the average (use 5.0). Fast finishers: also find and print the highest score using the max pattern.");
}

/* ---------------- 22 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Recap — What We Learned Today");
  const items=[
    ["Array","many values, one name, same type"],
    ["Index","position number, starts at 0"],
    ["Declare","int score[5];"],
    ["Array + loop","for i, use score[i]"],
    ["Tasks","sum · average · maximum"],
    ["Watch out","stay in bounds: 0 to size−1"],
  ];
  const cols=2, cw=5.9, ch=1.3, x0=0.6, y0=1.75, gx=0.35, gy=0.28;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.28,cy+0.35,0.6,SEA,"✓");
    s.addText(it[0],{x:cx+1.05,y:cy+0.15,w:cw-1.2,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:INK});
    s.addText(it[1],{x:cx+1.05,y:cy+0.66,w:cw-1.2,h:0.55,fontFace:BODY,fontSize:12.5,color:MUTE});
  });
  s.addNotes("Recap by asking. Re-hit index-from-0 and stay-in-bounds. Highlight the big idea: array + loop is the standard way to handle a group of values. Praise them — they can now process whole collections of data.");
}

/* ---------------- 23 — CHECKPOINT + REVIEW ---------------- */
{
  const s = slide();
  header(s, "Review & Think Deeper");
  card(s,0.6,1.6,12.15,1.15,CARD);
  badge(s,0.9,1.85,0.65,AMBER,"?",DARK);
  s.addText([
    {text:"Checkpoint:  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"In an array of size 5, what are the valid indexes, and what is score[5]?",options:{color:INK,fontSize:16}},
  ],{x:1.75,y:1.6,w:10.7,h:1.15,fontFace:BODY,valign:"middle"});
  s.addText("Think deeper — discuss with a seatmate:",{x:0.7,y:2.95,w:11,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:MUTE});
  const qs=[
    "Which needs an array: storing one age, or storing 30 students' ages? Why?",
    "Why is a loop the natural partner for an array?",
    "Why must a loop over a size-5 array use i < 5 and not i <= 5?",
    "How would you change the 'find max' code to find the LOWEST value instead?",
    "Describe a real app that stores a list of related values in an array.",
  ];
  card(s,0.6,3.4,12.15,3.15,WHITE);
  s.addText(qs.map((q,i)=>({text:q,options:{bullet:{indent:20},breakLine:i!==qs.length-1,paraSpaceAfter:10,fontFace:BODY,fontSize:15,color:INK}})),
    {x:1.0,y:3.65,w:11.4,h:2.7,valign:"top"});
  s.addNotes("Checkpoint first (valid indexes 0–4; score[5] is out of bounds — doesn't exist). Q1 targets the CLO 3 skill: identifying when an array fits. Q3 reinforces the bounds/off-by-one logic the diagnostics flagged. Reward reasoning over syntax.");
}

/* ---------------- 24 — NEXT WEEK PRIMER ---------------- */
{
  const s = slide(true);
  s.addText("See You Next Week!",{x:0.8,y:1.4,w:11.7,h:0.9,fontFace:HEAD,fontSize:40,bold:true,color:WHITE});
  s.addText("Week 11 — Pointers and References",{x:0.82,y:2.5,w:11.7,h:0.6,fontFace:BODY,fontSize:22,color:SEA});
  s.addText("We'll look at WHERE data actually lives in the computer's memory.",
    {x:0.82,y:3.2,w:11.5,h:0.6,fontFace:BODY,fontSize:16,italic:true,color:"CFE9EC"});
  card(s,0.8,4.2,11.7,2.1,"0C384A");
  s.addText("Think about this before next week:",{x:1.1,y:4.4,w:11,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"Your house has an address. Someone can find your house using just that address — without carrying the whole house around.\n",options:{fontSize:15,color:"E8F4F6",breakLine:true,paraSpaceAfter:8}},
    {text:"What if a variable also had an \"address,\" and we could point to it? That's the idea behind pointers.",options:{fontSize:15,italic:true,color:"9FD9DD"}},
  ],{x:1.1,y:4.85,w:11.2,h:1.3,fontFace:BODY,valign:"top"});
  s.addNotes("End on curiosity, no home coding. (Week 10 is the Midterm — mention it's coming and this closes the pre-midterm material.) The house-address analogy previews pointers: every variable sits at a memory address, and a pointer holds that address. Keep it light and intriguing.");
}

p.writeFile({ fileName: "/sessions/magical-cool-shannon/mnt/outputs/Week09_Arrays.pptx" }).then(f=>console.log("WROTE", f, "slides:", n));
