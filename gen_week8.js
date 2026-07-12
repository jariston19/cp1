const pptxgen = require("pptxgenjs");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "ITC 12";
p.title = "Computer Programming 1 - Week 8";

const DARK = "04293A", TEAL = "046E8F", SEA = "0F9D9D", AMBER = "F4A81D";
const INK = "1F3540", MUTE = "6A7C84", WHITE = "FFFFFF";
const CARD = "F2F8F9", LINEC = "D8E6EA", CODEBG = "062A3A", RED = "C0392B", REDBG = "FBEEEC", REDINK = "92392B", GREEN = "1E7B4F";
const HEAD = "Cambria", BODY = "Calibri", MONO = "Courier New";
const WK = "W8";

let n = 0;
function slide(dark) {
  n++;
  const s = p.addSlide();
  s.background = { color: dark ? DARK : WHITE };
  if (!dark) {
    s.addText("ITC 12 · Computer Programming 1 · Week 8", { x:0.5, y:7.08, w:8, h:0.3, fontFace:BODY, fontSize:9, color:MUTE });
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
// trace table: cols = array of {label,w}; rows = array of arrays of strings
function trace(s, x, y, cols, rows) {
  let cx=x;
  cols.forEach(c=>{ s.addShape("rect",{x:cx,y,w:c.w,h:0.5,fill:{color:TEAL}}); s.addText(c.label,{x:cx,y,w:c.w,h:0.5,align:"center",valign:"middle",fontFace:BODY,fontSize:13,bold:true,color:WHITE}); cx+=c.w; });
  rows.forEach((r,i)=>{
    let rx=x; const ry=y+0.5+i*0.48;
    r.forEach((cell,j)=>{
      s.addShape("rect",{x:rx,y:ry,w:cols[j].w,h:0.48,fill:{color:i%2?WHITE:CARD},line:{color:LINEC,width:0.5}});
      s.addText(cell,{x:rx,y:ry,w:cols[j].w,h:0.48,align:"center",valign:"middle",fontFace:MONO,fontSize:13,color:INK});
      rx+=cols[j].w;
    });
  });
}

/* ---------------- 1 — TITLE ---------------- */
{
  const s = slide(true);
  s.addText("COMPUTER PROGRAMMING 1", { x:0.8, y:1.5, w:11.7, h:0.6, fontFace:BODY, fontSize:18, color:SEA, charSpacing:3 });
  s.addText("Loops", { x:0.8, y:2.05, w:11.7, h:1.3, fontFace:HEAD, fontSize:52, bold:true, color:WHITE });
  s.addText("Week 8 — Repeating steps automatically",
    { x:0.82, y:3.45, w:11.7, h:0.6, fontFace:BODY, fontSize:18, italic:true, color:"CFE9EC" });
  badge(s, 0.85, 4.65, 0.55, AMBER, "8", DARK);
  s.addText("Let the computer do the boring repetition — that's what it's best at.",
    { x:1.55, y:4.65, w:10.8, h:0.55, fontFace:BODY, fontSize:15, color:"9FD9DD", valign:"middle" });
  s.addText("Southland College · School of Engineering, Computer Studies and Architecture",
    { x:0.82, y:6.6, w:11.7, h:0.4, fontFace:BODY, fontSize:12, color:"7FB6BC" });
  s.addNotes("INSTRUCTOR NOTE (cohort): Loops are logic-heavy and this group is weakest in logical reasoning — go slow and TRACE every example by hand using the trace tables. Open with the 60-students problem from last week: repeating a step 60 times without copy-paste. The key mental model all lesson: start, condition, update.");
}

/* ---------------- 2 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Last Meeting — Quick Recap");
  const items=[
    ["Function","named block that does one task"],
    ["Define & call","write once, run by name + ( )"],
    ["Parameters / return","inputs in, result out"],
    ["Why functions","reusable · readable · maintainable"],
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
    {text:"To greet 60 students, writing 60 cout lines is exhausting. What if one instruction could repeat itself 60 times?",options:{color:INK,fontSize:16}},
  ],{x:1.85,y:4.95,w:10.6,h:1.4,fontFace:BODY,valign:"middle"});
  s.addNotes("Recall functions handled REUSE of a block. Loops handle REPETITION of a block. The 60-students warm-up is the perfect motivation — nobody wants to type 60 near-identical lines. A loop writes it once and repeats.");
}

/* ---------------- 3 — OBJECTIVES ---------------- */
{
  const s = slide();
  header(s, "Today's Learning Objectives");
  card(s,0.6,1.7,7.7,4.9,WHITE);
  s.addText("By the end of this meeting, you will be able to:", {x:0.95,y:1.95,w:7,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  const objs=[
    "Explain what a loop is and when to use one.",
    "Identify a loop's three parts: start, condition, update.",
    "Write while, for, and do-while loops.",
    "Trace a loop to predict its output.",
    "Avoid infinite loops and off-by-one errors.",
  ];
  s.addText(bullets(objs,{fontSize:15,color:INK,paraSpaceAfter:11}), {x:0.95,y:2.5,w:7,h:3.9,valign:"top"});
  card(s,8.6,1.7,4.2,4.9,CARD);
  s.addText("Curriculum Alignment",{x:8.9,y:1.95,w:3.6,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  badge(s,8.9,2.55,0.7,AMBER,"CLO 1",DARK);
  s.addText([
    {text:"CLO 1\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain fundamental computing concepts and logical reasoning in basic C++ programs, including control structures.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:9.75,y:2.5,w:2.85,h:1.6,valign:"top",fontFace:BODY});
  s.addText([
    {text:"Week 8 ILO\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain the use of repetition structures to solve iterative programming problems.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:8.9,y:4.35,w:3.7,h:2.0,valign:"top",fontFace:BODY});
  s.addNotes("Read aloud. Objective 2 (the three parts) is the anchor — every loop we write today has a start, a condition, and an update. Objective 4 (tracing) proves understanding; we'll use trace tables repeatedly.");
}

/* ---------------- 4 — THE PROBLEM ---------------- */
{
  const s = slide();
  header(s, "The Problem: Doing It Over and Over");
  card(s,0.6,1.85,6.5,4.4,REDBG);
  s.addText("Without a loop",{x:0.95,y:2.1,w:5.5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:RED});
  code(s,0.95,2.55,5.9,2.5,[
    {text:"cout << \"Student 1\";",options:{color:"F6A5A0",breakLine:true}},
    {text:"cout << \"Student 2\";",options:{color:"F6A5A0",breakLine:true}},
    {text:"cout << \"Student 3\";",options:{color:"F6A5A0",breakLine:true}},
    {text:"// ... 57 more lines!",options:{color:"F6A5A0",breakLine:false}},
  ]);
  s.addText("Tedious, easy to mistype, and impossible if you don't know the count ahead of time.",
    {x:0.95,y:5.25,w:5.9,h:0.9,fontFace:BODY,fontSize:13.5,color:REDINK,valign:"top"});
  card(s,7.35,1.85,5.4,4.4,CARD);
  s.addText("With a loop",{x:7.65,y:2.1,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:TEAL});
  code(s,7.65,2.55,4.8,1.9,[
    {text:"for (int i = 1;",options:{color:"E8F4F6",breakLine:true}},
    {text:"     i <= 60; i++)",options:{color:"E8F4F6",breakLine:true}},
    {text:"  cout << \"Student \"",options:{color:"E8F4F6",breakLine:true}},
    {text:"       << i;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  s.addText("Four lines do the work of sixty. Change 60 to 600 — still four lines.",
    {x:7.65,y:4.6,w:4.8,h:0.9,fontFace:BODY,fontSize:13.5,italic:true,color:MUTE,valign:"top"});
  s.addNotes("Show the pain, then the payoff: a loop replaces 60 lines with four, and scales effortlessly. Don't explain the for-syntax yet — just let them feel how much shorter it is. Details come soon.");
}

/* ---------------- 5 — DIVIDER: WHAT IS A LOOP ---------------- */
divider("What is a Loop?", "01", "Repeat a block of code while a condition is true").addNotes(
  "Ask for everyday repeats: brushing each tooth, doing each rep at the gym, ringing each customer. Repetition is everywhere.");

/* ---------------- 6 — WHAT IS A LOOP ---------------- */
{
  const s = slide();
  header(s, "What is a Loop?");
  card(s,0.6,1.8,6.0,4.5,WHITE);
  s.addText("A loop repeats a block of code as long as a condition stays true.",
    {x:0.95,y:2.1,w:5.3,h:1.3,fontFace:BODY,fontSize:19,color:INK,valign:"top"});
  s.addText("Each repeat is called an iteration. The loop stops when the condition becomes false.",
    {x:0.95,y:3.4,w:5.3,h:1.4,fontFace:BODY,fontSize:16,color:MUTE,valign:"top"});
  card(s,6.95,1.8,5.8,4.5,CARD);
  s.addText("Analogy: doing reps",{x:7.3,y:2.05,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText([
    {text:"\"Do push-ups WHILE you have fewer than 10.\"\n\n",options:{fontSize:15,color:INK,breakLine:true}},
    {text:"You repeat the same action, counting up, and stop the moment you reach 10.\n\n",options:{fontSize:15,color:MUTE,breakLine:true}},
    {text:"A loop is that instruction, for code.",options:{fontSize:15,bold:true,color:INK}},
  ],{x:7.3,y:2.6,w:5.1,h:3.5,fontFace:BODY,valign:"top"});
  s.addNotes("Anchor in physical repetition — reps at the gym, steps while walking. 'WHILE fewer than 10, keep going.' Introduce the word 'iteration' = one repeat. The stop happens when the condition turns false. Keep it concrete for this cohort.");
}

/* ---------------- 7 — THREE PARTS ---------------- */
{
  const s = slide();
  header(s, "Every Loop Needs Three Things");
  const parts=[
    ["Start","Set a counter's first value","int i = 1;",TEAL],
    ["Condition","Keep going WHILE this is true","i <= 5",SEA],
    ["Update","Change the counter each time","i++","F4A81D"],
  ];
  parts.forEach((r,i)=>{
    const cx=0.6+i*4.15;
    card(s,cx,1.95,3.85,3.5,WHITE);
    badge(s,cx+1.42,2.3,1.0,r[3],String(i+1),i===2?DARK:WHITE);
    s.addText(r[0],{x:cx+0.2,y:3.5,w:3.45,h:0.5,fontFace:BODY,fontSize:20,bold:true,color:INK,align:"center"});
    s.addText(r[1],{x:cx+0.3,y:4.05,w:3.25,h:0.8,fontFace:BODY,fontSize:13.5,color:MUTE,align:"center",valign:"top"});
    s.addShape("roundRect",{x:cx+0.65,y:4.9,w:2.55,h:0.45,rectRadius:0.05,fill:{color:CODEBG}});
    s.addText(r[2],{x:cx+0.65,y:4.9,w:2.55,h:0.45,align:"center",valign:"middle",fontFace:MONO,fontSize:14,color:"F4C77B"});
  });
  s.addText("Miss the UPDATE and the loop never stops. Miss the CONDITION and it can't decide when to stop.",
    {x:0.6,y:5.75,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL,align:"center"});
  s.addNotes("THE most important slide of the lesson. Drill it: start, condition, update. i++ means 'add 1 to i' — the update. Every loop we write must have all three, or it breaks. Have the class repeat 'start, condition, update' aloud. Refer back to this constantly.");
}

/* ---------------- 8 — DIVIDER: WHILE ---------------- */
divider("The while Loop", "02", "Repeat while a condition is true").addNotes(
  "Start with while because its three parts are separate and visible.");

/* ---------------- 9 — WHILE SYNTAX ---------------- */
{
  const s = slide();
  header(s, "Writing a while Loop");
  code(s,0.6,1.9,7.0,3.0,[
    {text:"int i = 1;        ",options:{color:"F4C77B"}},{text:"// start",options:{color:"6F9BB0",breakLine:true}},
    {text:"while (i <= 5) {  ",options:{color:"E8F4F6"}},{text:"// condition",options:{color:"6F9BB0",breakLine:true}},
    {text:"    cout << i;",options:{color:"E8F4F6",breakLine:true}},
    {text:"    i++;          ",options:{color:"F4C77B"}},{text:"// update",options:{color:"6F9BB0",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,7.75,1.9,5.0,3.0,CARD);
  s.addText("The three parts",{x:8.05,y:2.1,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"start  ",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:14}},
    {text:"before the loop\n\n",options:{fontSize:13.5,color:MUTE,breakLine:true}},
    {text:"condition  ",options:{fontFace:MONO,bold:true,color:SEA,fontSize:14}},
    {text:"in the (  )\n\n",options:{fontSize:13.5,color:MUTE,breakLine:true}},
    {text:"update  ",options:{fontFace:MONO,bold:true,color:AMBER,fontSize:14}},
    {text:"inside the block",options:{fontSize:13.5,color:MUTE}},
  ],{x:8.05,y:2.55,w:4.5,h:2.3,fontFace:BODY,valign:"top"});
  s.addText("Read it as:  \"WHILE i is 5 or less, print i and add one.\"",
    {x:0.6,y:5.1,w:12,h:0.5,fontFace:BODY,fontSize:16,italic:true,color:TEAL});
  s.addNotes("Point out where each of the three parts lives in a while loop: start ABOVE, condition in ( ), update INSIDE. This separation makes while great for teaching. Read the loop as an English sentence.");
}

/* ---------------- 10 — WHILE TRACE ---------------- */
{
  const s = slide();
  header(s, "Trace the while Loop");
  code(s,0.6,1.9,5.8,2.6,[
    {text:"int i = 1;",options:{color:"F4C77B",breakLine:true}},
    {text:"while (i <= 5) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << i << \" \";",options:{color:"E8F4F6",breakLine:true}},
    {text:"    i++;",options:{color:"F4C77B",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  trace(s, 6.7, 1.9,
    [{label:"i",w:1.2},{label:"i <= 5?",w:2.0},{label:"prints",w:1.8}],
    [["1","true","1"],["2","true","2"],["3","true","3"],["4","true","4"],["5","true","5"],["6","false","stop"]]);
  card(s,0.6,4.9,5.8,1.0,DARK);
  s.addText("Output:",{x:0.9,y:4.9,w:1.4,h:1.0,fontFace:BODY,fontSize:14,bold:true,color:SEA,valign:"middle"});
  s.addText("1 2 3 4 5",{x:2.1,y:4.9,w:4.0,h:1.0,fontFace:MONO,fontSize:16,color:"5AE68A",valign:"middle"});
  s.addNotes("Trace it row by row with the table — this is the core skill. For each pass: check the condition, print, then update. When i becomes 6, 6<=5 is false, so the loop stops (6 is never printed). This 'stops at 6' moment is where off-by-one intuition is built.");
}

/* ---------------- 11 — INFINITE LOOP ---------------- */
{
  const s = slide();
  header(s, "Danger: The Infinite Loop");
  card(s,0.6,1.9,6.0,4.3,REDBG);
  s.addText("Forgot the update",{x:0.95,y:2.1,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:RED});
  code(s,0.95,2.55,5.1,2.0,[
    {text:"int i = 1;",options:{color:"F6A5A0",breakLine:true}},
    {text:"while (i <= 5) {",options:{color:"F6A5A0",breakLine:true}},
    {text:"    cout << i;",options:{color:"F6A5A0",breakLine:true}},
    {text:"}  // no i++ !",options:{color:"F6A5A0",breakLine:false}},
  ]);
  s.addText("i stays 1 forever, so i <= 5 is always true. The loop never ends — the program freezes.",
    {x:0.95,y:4.7,w:5.1,h:1.3,fontFace:BODY,fontSize:13.5,color:REDINK,valign:"top"});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("How to avoid it",{x:7.3,y:2.1,w:5,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  s.addText(bullets([
    "Always change the counter inside the loop.",
    "Make sure the condition can become false.",
    "If your program hangs, suspect a missing update.",
  ],{fontSize:15,color:INK}),{x:7.3,y:2.7,w:5.1,h:2.6,valign:"top"});
  s.addText("(In Code::Blocks, close the frozen window to stop it.)",{x:7.3,y:5.4,w:5.1,h:0.5,fontFace:BODY,fontSize:12.5,italic:true,color:MUTE});
  s.addNotes("Infinite loops WILL happen this week — normalize it. The cause is almost always a missing or wrong update, so the condition never turns false. Demo one live, then show how to kill the frozen console window. Tie back to the three parts: the update is what eventually stops the loop.");
}

/* ---------------- 12 — DIVIDER: FOR ---------------- */
divider("The for Loop", "03", "All three parts on one tidy line").addNotes(
  "for is the most common loop when you know how many times to repeat. It packs start, condition, update together.");

/* ---------------- 13 — FOR SYNTAX ---------------- */
{
  const s = slide();
  header(s, "Writing a for Loop");
  code(s,0.6,1.9,9.0,1.4,[
    {text:"for (int i = 1; i <= 5; i++) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << i;",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  const parts=[["int i = 1","start",TEAL],["i <= 5","condition",SEA],["i++","update","F4A81D"]];
  parts.forEach((r,i)=>{
    const cx=0.6+i*4.15;
    card(s,cx,3.6,3.85,1.6,WHITE);
    s.addShape("roundRect",{x:cx+0.3,y:3.85,w:3.25,h:0.55,rectRadius:0.05,fill:{color:CODEBG}});
    s.addText(r[0],{x:cx+0.3,y:3.85,w:3.25,h:0.55,align:"center",valign:"middle",fontFace:MONO,fontSize:15,color:"F4C77B"});
    s.addText(r[1],{x:cx+0.3,y:4.5,w:3.25,h:0.5,align:"center",fontFace:BODY,fontSize:16,bold:true,color:r[2]});
  });
  s.addText("All three parts sit in the ( ), separated by semicolons — start ; condition ; update.",
    {x:0.6,y:5.5,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL,align:"center"});
  s.addNotes("for is while's three parts packed onto one line, separated by semicolons: start ; condition ; update. Same behavior, tidier. Point out the two semicolons inside the ( ) — a common typo is using commas. for shines when you know the count in advance.");
}

/* ---------------- 14 — FOR TRACE ---------------- */
{
  const s = slide();
  header(s, "Trace the for Loop");
  code(s,0.6,1.9,5.8,2.2,[
    {text:"for (int i = 1;",options:{color:"E8F4F6",breakLine:true}},
    {text:"     i <= 3; i++) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"  cout << i*i << \" \";",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  trace(s, 6.7, 1.9,
    [{label:"i",w:1.2},{label:"i <= 3?",w:2.0},{label:"prints i*i",w:2.2}],
    [["1","true","1"],["2","true","4"],["3","true","9"],["4","false","stop"]]);
  card(s,0.6,4.55,5.8,1.0,DARK);
  s.addText("Output:",{x:0.9,y:4.55,w:1.4,h:1.0,fontFace:BODY,fontSize:14,bold:true,color:SEA,valign:"middle"});
  s.addText("1 4 9",{x:2.1,y:4.55,w:4.0,h:1.0,fontFace:MONO,fontSize:16,color:"5AE68A",valign:"middle"});
  s.addText("The body can do anything — here it prints i squared each pass.",
    {x:0.6,y:5.75,w:12,h:0.5,fontFace:BODY,fontSize:14,italic:true,color:MUTE});
  s.addNotes("Trace with the table again. Show the loop body can compute, not just print the counter (here i*i). Same start-condition-update rhythm. When i=4, 4<=3 is false, loop stops. Have the class predict the last row before revealing.");
}

/* ---------------- 15 — WHILE vs FOR ---------------- */
{
  const s = slide();
  header(s, "while vs for — Which to Use?");
  card(s,0.6,1.9,6.0,4.3,WHITE);
  s.addText("Use for when…",{x:0.95,y:2.15,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  s.addText(bullets([
    "You know how many times to repeat.",
    "Counting: 1 to 10, 0 to 59, etc.",
    "Example: print 60 students.",
  ],{fontSize:15,color:INK}),{x:0.95,y:2.75,w:5.1,h:2.5,valign:"top"});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("Use while when…",{x:7.3,y:2.15,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText(bullets([
    "You DON'T know the count ahead of time.",
    "Repeat until something happens.",
    "Example: keep asking until input is valid.",
  ],{fontSize:15,color:INK}),{x:7.3,y:2.75,w:5.1,h:2.5,valign:"top"});
  s.addText("Both can do the same jobs — pick the one that reads more clearly for the task.",
    {x:0.6,y:5.5,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL,align:"center"});
  s.addNotes("Simple rule of thumb: known count → for; unknown, 'repeat until' → while. They're interchangeable in power, so choose for readability. Reassure students they don't need to agonize over the choice.");
}

/* ---------------- 16 — DO-WHILE ---------------- */
{
  const s = slide();
  header(s, "The do-while Loop");
  code(s,0.6,1.9,6.4,2.6,[
    {text:"int i = 1;",options:{color:"F4C77B",breakLine:true}},
    {text:"do {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << i;",options:{color:"E8F4F6",breakLine:true}},
    {text:"    i++;",options:{color:"F4C77B",breakLine:true}},
    {text:"} while (i <= 5);",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,7.15,1.9,5.6,2.6,CARD);
  s.addText("Runs at least once",{x:7.45,y:2.1,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText("The block runs FIRST, then the condition is checked at the bottom. So it always executes at least one time — even if the condition starts false.",
    {x:7.45,y:2.65,w:5.1,h:1.7,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  s.addText("Great for menus:  show the menu once, then repeat while the user keeps choosing.",
    {x:0.6,y:5.0,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("do-while checks the condition at the BOTTOM, so the body always runs at least once. Contrast with while, which might run zero times. Classic use: a menu you want to show at least once. Keep this brief — if/while/for are the workhorses.");
}

/* ---------------- 17 — DIVIDER: PATTERNS ---------------- */
divider("Common Loop Patterns", "04", "Counting, summing, and filtering").addNotes(
  "A few patterns cover most real loops. Recognizing them is more useful than memorizing syntax.");

/* ---------------- 18 — SUMMING ---------------- */
{
  const s = slide();
  header(s, "Pattern: Adding Things Up");
  code(s,0.6,1.9,6.2,2.8,[
    {text:"int total = 0;",options:{color:"F4C77B",breakLine:true}},
    {text:"for (int i = 1; i <= 5; i++) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    total += i;",options:{color:"F4C77B",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:true}},
    {text:"cout << total;  ",options:{color:"E8F4F6"}},{text:"// 15",options:{color:"6F9BB0"}},
  ]);
  trace(s, 6.9, 1.9,
    [{label:"i",w:1.1},{label:"total += i",w:2.2},{label:"total",w:1.6}],
    [["1","0 + 1","1"],["2","1 + 2","3"],["3","3 + 3","6"],["4","6 + 4","10"],["5","10 + 5","15"]]);
  s.addText("An accumulator: total starts at 0 and grows each pass. 1+2+3+4+5 = 15.",
    {x:0.6,y:5.2,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("The accumulator pattern: a running total that starts at 0 and grows each iteration with +=. Trace the table so they SEE total change: 1, 3, 6, 10, 15. This pattern powers averages, bills, and scores. Starting total at 0 is essential — ask what happens if you forget.");
}

/* ---------------- 19 — LOOP + CONDITION ---------------- */
{
  const s = slide();
  header(s, "Pattern: Loop + Condition");
  code(s,0.6,1.9,6.4,2.6,[
    {text:"for (int i = 1; i <= 10; i++) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    if (i % 2 == 0) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"        cout << i << \" \";",options:{color:"E8F4F6",breakLine:true}},
    {text:"    }",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,7.15,1.9,5.6,2.6,DARK);
  s.addText("Output",{x:7.45,y:2.1,w:5,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:SEA});
  s.addShape("rect",{x:7.45,y:2.6,w:5.0,h:1.5,fill:{color:"000000"}});
  s.addText("2 4 6 8 10",{x:7.65,y:2.75,w:4.6,h:1.2,fontFace:MONO,fontSize:16,color:"5AE68A",valign:"top"});
  s.addText("Loops and if-statements work together: check EACH number, print only the even ones (i % 2 == 0).",
    {x:0.6,y:4.9,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addText("This combines Week 6 (decisions) with Week 8 (repetition) — a very common team-up.",
    {x:0.6,y:5.5,w:12,h:0.5,fontFace:BODY,fontSize:14,color:MUTE});
  s.addNotes("Show loops and conditionals teaming up — the loop visits every number, the if decides which to keep. Reuses modulo (i%2==0 = even) from Week 3. This combination is extremely common; point out it connects three past lessons.");
}

/* ---------------- 20 — COMMON MISTAKES ---------------- */
{
  const s = slide();
  header(s, "Common Mistakes to Avoid");
  const rows=[["Forgot the update → infinite loop","Change the counter (i++) inside"],["for (i=1; i<=5; i++);  ← semicolon","Remove the ; after the ( )"],["i < 5 when you meant i <= 5","Off-by-one: check the last value"],["Used = instead of == in condition","== compares: while (i == 5)"]];
  s.addText("Wrong",{x:1.9,y:1.75,w:4.5,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:RED});
  s.addText("Fix",{x:8.1,y:1.75,w:4.5,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  rows.forEach((r,i)=>{
    const cy=2.25+i*1.02;
    card(s,0.6,cy,6.1,0.85,REDBG);
    s.addText(r[0],{x:0.95,y:cy,w:5.5,h:0.85,fontFace:BODY,fontSize:13.5,color:REDINK,valign:"middle"});
    s.addText("→",{x:6.75,y:cy,w:0.55,h:0.85,fontFace:BODY,fontSize:22,bold:true,color:AMBER,align:"center",valign:"middle"});
    card(s,7.35,cy,5.4,0.85,CARD);
    s.addText(r[1],{x:7.65,y:cy,w:4.8,h:0.85,fontFace:BODY,fontSize:14,color:INK,valign:"middle"});
  });
  s.addNotes("Infinite loops (missing update) and off-by-one (< vs <=) are the two biggest. The stray semicolon after for(...) is sneaky — it makes an empty loop body. Match a stuck student's symptom to a row. Tracing catches off-by-one every time.");
}

/* ---------------- 21 — PREDICT ---------------- */
{
  const s = slide();
  header(s, "Predict the Output");
  s.addText("Trace each loop by hand. What prints?",{x:0.6,y:1.6,w:12,h:0.4,fontFace:BODY,fontSize:15,color:INK});
  code(s,0.6,2.15,5.9,2.5,[
    {text:"for (int i = 3; i >= 1; i--) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << i << \" \";",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  code(s,6.85,2.15,5.9,2.5,[
    {text:"int s = 0;",options:{color:"F4C77B",breakLine:true}},
    {text:"for (int i = 1; i <= 4; i++)",options:{color:"E8F4F6",breakLine:true}},
    {text:"    s += 2;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << s;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,0.6,4.9,5.9,0.95,CARD);
  s.addText([{text:"Answer:  ",options:{bold:true,color:TEAL,fontSize:15}},{text:"3 2 1   (counts DOWN)",options:{color:INK,fontSize:15}}],{x:0.9,y:4.9,w:5.4,h:0.95,valign:"middle",fontFace:BODY});
  card(s,6.85,4.9,5.9,0.95,CARD);
  s.addText([{text:"Answer:  ",options:{bold:true,color:TEAL,fontSize:15}},{text:"8   (2 added four times)",options:{color:INK,fontSize:15}}],{x:7.15,y:4.9,w:5.4,h:0.95,valign:"middle",fontFace:BODY});
  s.addNotes("Cover the answers and have the class predict. Left one shows a counter going DOWN (i-- with i>=1) → 3 2 1. Right one is the accumulator: 2 added four times = 8. Both need a hand-trace — exactly the skill this cohort must build. Reveal only after they commit.");
}

/* ---------------- 22 — HANDS ON ---------------- */
{
  const s = slide();
  header(s, "Your Turn — Countdown & Sum");
  card(s,0.6,1.85,6.05,4.5,WHITE);
  s.addText("Task",{x:0.95,y:2.1,w:5,h:0.45,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  s.addText(bullets([
    "Print the numbers 1 to 10 with a for loop.",
    "On a new run, print 10 down to 1.",
    "Then compute the sum of 1 to 10.",
    "Print the total (it should be 55).",
  ],{fontSize:14.5}),{x:0.95,y:2.55,w:5.4,h:3.2,valign:"top"});
  card(s,6.85,1.85,5.9,4.5,CARD);
  s.addText("Starter",{x:7.2,y:2.05,w:5,h:0.45,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  code(s,7.2,2.55,5.25,3.5,[
    {text:"int total = 0;",options:{color:"F4C77B",breakLine:true}},
    {text:"for (int i = 1; i <= 10; i++) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << i << \" \";",options:{color:"E8F4F6",breakLine:true}},
    {text:"    total += i;",options:{color:"F4C77B",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:true}},
    {text:"cout << total;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  s.addNotes("Hands-on in class; pair students without a PC. Watch for infinite loops (missing i++), off-by-one (i<10 vs i<=10), and forgetting to start total at 0. Fast finishers: sum only the even numbers, or ask the user for the upper limit with cin.");
}

/* ---------------- 23 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Recap — What We Learned Today");
  const items=[
    ["Loop","repeat a block while a condition is true"],
    ["3 parts","start · condition · update"],
    ["while","condition checked at the top"],
    ["for","all 3 parts on one line; known count"],
    ["do-while","runs at least once"],
    ["Watch out","infinite loops & off-by-one"],
  ];
  const cols=2, cw=5.9, ch=1.3, x0=0.6, y0=1.75, gx=0.35, gy=0.28;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.28,cy+0.35,0.6,SEA,"✓");
    s.addText(it[0],{x:cx+1.05,y:cy+0.15,w:cw-1.2,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:INK});
    s.addText(it[1],{x:cx+1.05,y:cy+0.66,w:cw-1.2,h:0.55,fontFace:BODY,fontSize:12.5,color:MUTE});
  });
  s.addNotes("Recap by asking. Re-chant 'start, condition, update'. Re-hit the two dangers: infinite loops and off-by-one. Praise them — repetition is a superpower; their programs can now handle 10 or 10,000 items with the same few lines.");
}

/* ---------------- 24 — CHECKPOINT + REVIEW ---------------- */
{
  const s = slide();
  header(s, "Review & Think Deeper");
  card(s,0.6,1.6,12.15,1.15,CARD);
  badge(s,0.9,1.85,0.65,AMBER,"?",DARK);
  s.addText([
    {text:"Checkpoint:  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"What are the three parts every loop needs, and what happens if you forget the update?",options:{color:INK,fontSize:16}},
  ],{x:1.75,y:1.6,w:10.7,h:1.15,fontFace:BODY,valign:"middle"});
  s.addText("Think deeper — discuss with a seatmate:",{x:0.7,y:2.95,w:11,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:MUTE});
  const qs=[
    "How many times does for (int i = 1; i <= 5; i++) run? What if it were i < 5?",
    "When would you choose a while loop instead of a for loop?",
    "Why must an accumulator (total) start at 0 before the loop?",
    "What is one way a loop can accidentally run forever?",
    "Describe a real task you could solve by repeating a step many times.",
  ];
  card(s,0.6,3.4,12.15,3.15,WHITE);
  s.addText(qs.map((q,i)=>({text:q,options:{bullet:{indent:20},breakLine:i!==qs.length-1,paraSpaceAfter:10,fontFace:BODY,fontSize:15,color:INK}})),
    {x:1.0,y:3.65,w:11.4,h:2.7,valign:"top"});
  s.addNotes("Checkpoint first (start/condition/update; forgetting update → infinite loop). Questions are think/pair/share. Q1 targets off-by-one reasoning (5 times vs 4), Q3 the accumulator logic — both weak spots the diagnostics flagged. Reward reasoning over syntax.");
}

/* ---------------- 25 — NEXT WEEK PRIMER ---------------- */
{
  const s = slide(true);
  s.addText("See You Next Week!",{x:0.8,y:1.4,w:11.7,h:0.9,fontFace:HEAD,fontSize:40,bold:true,color:WHITE});
  s.addText("Week 9 — Arrays",{x:0.82,y:2.5,w:11.7,h:0.6,fontFace:BODY,fontSize:22,color:SEA});
  s.addText("We'll store many values in ONE variable — and loop through them.",
    {x:0.82,y:3.2,w:11.5,h:0.6,fontFace:BODY,fontSize:16,italic:true,color:"CFE9EC"});
  card(s,0.8,4.2,11.7,2.1,"0C384A");
  s.addText("Think about this before next week:",{x:1.1,y:4.4,w:11,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"A class has 40 test scores. Making 40 separate variables (score1, score2, … score40) would be a nightmare.\n",options:{fontSize:15,color:"E8F4F6",breakLine:true,paraSpaceAfter:8}},
    {text:"What if ONE variable could hold all 40 scores, and a loop could visit each one? That's an array.",options:{fontSize:15,italic:true,color:"9FD9DD"}},
  ],{x:1.1,y:4.85,w:11.2,h:1.3,fontFace:BODY,valign:"top"});
  s.addNotes("End on curiosity, no home coding. The 40-scores scenario previews arrays: one variable holding many values, walked through with a loop — the natural pairing with this week's loops. Note how loops + arrays team up. Leave them feeling capable.");
}

p.writeFile({ fileName: "/sessions/magical-cool-shannon/mnt/outputs/Week08_Loops.pptx" }).then(f=>console.log("WROTE", f, "slides:", n));
