const pptxgen = require("pptxgenjs");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
p.author = "ITC 12";
p.title = "Computer Programming 1 - Week 2";

// ---- Palette (matches Week 1) ----
const DARK = "04293A", TEAL = "046E8F", SEA = "0F9D9D", AMBER = "F4A81D";
const INK = "1F3540", MUTE = "6A7C84", WHITE = "FFFFFF";
const CARD = "F2F8F9", LINEC = "D8E6EA", CODEBG = "062A3A";
const HEAD = "Cambria", BODY = "Calibri", MONO = "Courier New";
const WK = "W2";

let n = 0;
function slide(dark) {
  n++;
  const s = p.addSlide();
  s.background = { color: dark ? DARK : WHITE };
  if (!dark) {
    s.addText("ITC 12 · Computer Programming 1 · Week 2", { x:0.5, y:7.08, w:8, h:0.3, fontFace:BODY, fontSize:9, color:MUTE });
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
  s.addText(title, { x:1.95, y:2.55, w:10.5, h:1.1, fontFace:HEAD, fontSize:40, bold:true, color:WHITE, valign:"middle" });
  if (sub) s.addText(sub, { x:1.97, y:3.7, w:10.5, h:0.6, fontFace:BODY, fontSize:16, italic:true, color:"9FD9DD" });
  return s;
}
function bullets(items, opts) {
  return items.map((t,i)=>({ text:t, options:Object.assign({ bullet:{indent:14}, breakLine:true, paraSpaceAfter:8, fontFace:BODY, fontSize:16, color:INK }, opts||{}, i===items.length-1?{breakLine:false}:{}) }));
}

/* ---------------- 1 — TITLE ---------------- */
{
  const s = slide(true);
  s.addText("COMPUTER PROGRAMMING 1", { x:0.8, y:1.5, w:11.7, h:0.6, fontFace:BODY, fontSize:18, color:SEA, charSpacing:3 });
  s.addText("Variables and Data Types", { x:0.8, y:2.1, w:11.7, h:1.3, fontFace:HEAD, fontSize:50, bold:true, color:WHITE });
  s.addText("Week 2 — How programs store and remember information",
    { x:0.82, y:3.5, w:11.7, h:0.6, fontFace:BODY, fontSize:18, italic:true, color:"CFE9EC" });
  badge(s, 0.85, 4.7, 0.55, AMBER, "2", DARK);
  s.addText("Think of labeled boxes that hold your program's data.",
    { x:1.55, y:4.7, w:10.5, h:0.55, fontFace:BODY, fontSize:15, color:"9FD9DD", valign:"middle" });
  s.addText("Southland College · School of Engineering, Computer Studies and Architecture",
    { x:0.82, y:6.6, w:11.7, h:0.4, fontFace:BODY, fontSize:12, color:"7FB6BC" });
  s.addNotes("INSTRUCTOR NOTE (cohort): this Year-1 group tested at Low Preparedness — weakest in logical reasoning; math ~42%. Keep pace gentle, define every term, lean on the labeled-box analogy, and do lots of live typing. Open by calling back last week's Input-Process-Output: today we learn how the program HOLDS data during the Process step.");
}

/* ---------------- 2 — LAST MEETING RECAP ---------------- */
{
  const s = slide();
  header(s, "Last Meeting — Quick Recap");
  const items=[
    ["A computer","Obedient machine: Input → Process → Output"],
    ["A program","Step-by-step instructions, written in C++"],
    ["Write → Compile → Run","How our code becomes a result"],
    ["Code::Blocks","Our IDE — we press F9 to Build & Run"],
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
    {text:"In the scorekeeper example from last week, which numbers kept changing during the game? Today we learn where the program keeps them.",options:{color:INK,fontSize:16}},
  ],{x:1.85,y:4.95,w:10.6,h:1.4,fontFace:BODY,valign:"middle"});
  s.addNotes("Warm-up by ASKING, not telling — point to each recap card and have students fill in the meaning (active recall). Then the basketball scorekeeper warm-up bridges directly into variables: those changing numbers (scores, quarter) need somewhere to live. That 'somewhere' is a variable.");
}

/* ---------------- 3 — OBJECTIVES ---------------- */
{
  const s = slide();
  header(s, "Today's Learning Objectives");
  card(s,0.6,1.7,7.7,4.9,WHITE);
  s.addText("By the end of this meeting, you will be able to:", {x:0.95,y:1.95,w:7,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  const objs=[
    "Explain what a variable is and why programs need them.",
    "Declare and initialize a variable in C++.",
    "Identify the common data types: int, float/double, char, string, bool.",
    "Choose the right data type for a given piece of information.",
    "Explain what a constant is and follow C++ naming rules.",
  ];
  s.addText(bullets(objs,{fontSize:15,color:INK,paraSpaceAfter:12}), {x:0.95,y:2.5,w:7,h:3.9,valign:"top"});
  card(s,8.6,1.7,4.2,4.9,CARD);
  s.addText("Curriculum Alignment",{x:8.9,y:1.95,w:3.6,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  badge(s,8.9,2.55,0.7,AMBER,"CLO 1",DARK);
  s.addText([
    {text:"CLO 1\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain fundamental computing concepts used in basic C++ programs — including variables, data types, and operators.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:9.75,y:2.5,w:2.85,h:1.5,valign:"top",fontFace:BODY});
  s.addText([
    {text:"Week 2 ILO\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain how variables, constants, data types, and declarations are used to store and manipulate program data.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:8.9,y:4.25,w:3.7,h:2.1,valign:"top",fontFace:BODY});
  s.addNotes("Read objectives aloud slowly. Tie to CLO 1 — 'fundamental concepts'. Reassure: today is not about hard math, it's about giving names to information so the program can use it. Everyone can do this.");
}

/* ---------------- 4 — WHERE THIS FITS (IPO) ---------------- */
{
  const s = slide();
  header(s, "Where Variables Fit");
  s.addText("Remember Input → Process → Output? Variables are how the program HOLDS data while it works.",
    {x:0.6,y:1.7,w:12,h:0.6,fontFace:BODY,fontSize:17,color:INK});
  const steps=[["Input","Data comes in","stored in a variable"],["Process","We use & change it","using variables"],["Output","We show the result","from a variable"]];
  steps.forEach((r,i)=>{
    const cx=0.6+i*4.15;
    card(s,cx,2.5,3.85,2.8,i===1?CARD:WHITE);
    badge(s,cx+1.5,2.8,0.8,[TEAL,SEA,AMBER][i],r[0][0],i===2?DARK:WHITE);
    s.addText(r[0],{x:cx+0.2,y:3.75,w:3.45,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:INK,align:"center"});
    s.addText(r[1],{x:cx+0.3,y:4.3,w:3.25,h:0.45,fontFace:BODY,fontSize:14,color:INK,align:"center"});
    s.addText(r[2],{x:cx+0.3,y:4.72,w:3.25,h:0.5,fontFace:BODY,fontSize:12,italic:true,color:TEAL,align:"center"});
    if(i<2) s.addText("→",{x:cx+3.75,y:2.5,w:0.6,h:2.8,fontFace:BODY,fontSize:32,bold:true,color:AMBER,align:"center",valign:"middle"});
  });
  s.addText("A variable is the program's memory for one piece of information.",{x:0.6,y:5.7,w:12.15,h:0.5,fontFace:BODY,fontSize:16,italic:true,color:MUTE,align:"center"});
  s.addNotes("Connect firmly to last week's IPO frame — repetition of that model is deliberate, since the diagnostics showed this cohort struggles to identify inputs/processes/outputs. Variables are the containers data sits in at every stage. Keep reinforcing this frame all semester.");
}

/* ---------------- 5 — DIVIDER: VARIABLES ---------------- */
divider("Variables", "01", "Named boxes that store your program's data").addNotes(
  "Ask first: 'If your program needs to remember your age, where should it keep it?' Let them guess before defining 'variable'.");

/* ---------------- 6 — THE PROBLEM ---------------- */
{
  const s = slide();
  header(s, "Programs Need to Remember Things");
  card(s,0.6,1.8,12.15,1.6,CARD);
  s.addText("To do useful work, a program must store information and use it later — a name, an age, a score, a price.",
    {x:1.0,y:1.8,w:11.4,h:1.6,fontFace:BODY,fontSize:19,bold:true,color:INK,valign:"middle"});
  s.addText("Without a place to store data, the program would forget everything the instant it moves to the next line.",
    {x:0.6,y:3.7,w:12,h:0.7,fontFace:BODY,fontSize:16,color:MUTE,valign:"top"});
  s.addText([
    {text:"That storage place has a name and a value. We call it a ",options:{fontSize:18,color:INK}},
    {text:"variable.",options:{fontSize:18,bold:true,color:TEAL}},
  ],{x:0.6,y:4.6,w:12,h:0.7,fontFace:BODY,valign:"top"});
  s.addNotes("Make it concrete: without variables, a program is like a person with no short-term memory — every new instant, they forget what just happened. Variables give the program a place to 'write things down' so it can use them later.");
}

/* ---------------- 7 — WHAT IS A VARIABLE ---------------- */
{
  const s = slide();
  header(s, "What is a Variable?");
  card(s,0.6,1.8,6.0,4.6,WHITE);
  s.addText("A variable is a named container that stores a value — a value that can change.",
    {x:0.95,y:2.1,w:5.3,h:1.4,fontFace:BODY,fontSize:19,color:INK,valign:"top"});
  s.addText([
    {text:"Every variable has:\n",options:{fontSize:15,bold:true,color:TEAL,breakLine:true,paraSpaceAfter:6}},
    {text:"a name (a label),  a type (kind of value),  and a value (what's inside).",options:{fontSize:15,color:MUTE}},
  ],{x:0.95,y:3.6,w:5.3,h:1.8,fontFace:BODY,valign:"top"});
  card(s,6.95,1.8,5.8,4.6,CARD);
  s.addText("Analogy: labeled boxes",{x:7.3,y:2.05,w:5,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:AMBER});
  const boxes=[["age","18"],["name","\"Juan\""],["grade","'A'"]];
  boxes.forEach((b,i)=>{
    const by=2.75+i*1.05;
    s.addShape("roundRect",{x:7.3,y:by,w:1.9,h:0.85,rectRadius:0.06,fill:{color:WHITE},line:{color:TEAL,width:1.5}});
    s.addText(b[1],{x:7.3,y:by,w:1.9,h:0.85,align:"center",valign:"middle",fontFace:MONO,fontSize:16,bold:true,color:INK});
    s.addText("← labeled  "+b[0],{x:9.35,y:by,w:3.2,h:0.85,valign:"middle",fontFace:BODY,fontSize:14,color:MUTE});
  });
  s.addNotes("Lean hard on labeled boxes — this analogy carries the whole lesson. A box has a LABEL (the name) and CONTENTS (the value). You can open the box and swap the contents, but the label stays. Point at each drawn box as you explain name vs value.");
}

/* ---------------- 8 — DECLARING ---------------- */
{
  const s = slide();
  header(s, "Declaring a Variable");
  s.addText("To create a variable, we tell C++ its type and its name. This is called declaring.",
    {x:0.6,y:1.7,w:12,h:0.6,fontFace:BODY,fontSize:17,color:INK});
  code(s,0.6,2.5,7.6,1.3,[
    {text:"int age;",options:{color:"F4C77B",breakLine:true}},
    {text:"string name;",options:{color:"F4C77B",breakLine:false}},
  ]);
  card(s,8.45,2.5,4.3,1.3,CARD);
  s.addText("Pattern:",{x:8.75,y:2.6,w:3.7,h:0.4,fontFace:BODY,fontSize:13,bold:true,color:TEAL});
  s.addText("type  name ;",{x:8.75,y:3.0,w:3.7,h:0.6,fontFace:MONO,fontSize:16,bold:true,color:INK});
  s.addText([
    {text:"int age;",options:{fontFace:MONO,fontSize:15,bold:true,color:TEAL}},
    {text:"  →  makes a box named ",options:{fontFace:BODY,fontSize:15,color:INK}},
    {text:"age",options:{fontFace:MONO,fontSize:15,color:INK}},
    {text:" that can hold a whole number.",options:{fontFace:BODY,fontSize:15,color:INK}},
  ],{x:0.6,y:4.2,w:12,h:0.6,valign:"top"});
  s.addText([
    {text:"string name;",options:{fontFace:MONO,fontSize:15,bold:true,color:TEAL}},
    {text:"  →  makes a box named ",options:{fontFace:BODY,fontSize:15,color:INK}},
    {text:"name",options:{fontFace:MONO,fontSize:15,color:INK}},
    {text:" that can hold text.",options:{fontFace:BODY,fontSize:15,color:INK}},
  ],{x:0.6,y:4.9,w:12,h:0.6,valign:"top"});
  s.addText("Don't forget the semicolon ;  at the end — just like a period.",{x:0.6,y:5.8,w:12,h:0.5,fontFace:BODY,fontSize:14,italic:true,color:MUTE});
  s.addNotes("Declaring = reserving an empty box and putting a label on it. Read the pattern aloud: 'type, then name, then semicolon.' Have the class say it with you. Reinforce the semicolon since missing it is the #1 error carried over from Week 1.");
}

/* ---------------- 9 — INITIALIZING ---------------- */
{
  const s = slide();
  header(s, "Giving It a Value (Initializing)");
  s.addText("Initializing means putting the first value into the box, using the = sign.",
    {x:0.6,y:1.7,w:12,h:0.6,fontFace:BODY,fontSize:17,color:INK});
  code(s,0.6,2.5,7.6,2.0,[
    {text:"int age = 18;",options:{color:"F4C77B",breakLine:true}},
    {text:"string name = \"Juan\";",options:{color:"F4C77B",breakLine:true}},
    {text:"double price = 25.50;",options:{color:"F4C77B",breakLine:false}},
  ]);
  card(s,8.45,2.5,4.3,2.0,CARD);
  s.addText("=  means \"put into\"",{x:8.75,y:2.7,w:3.7,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  s.addText("It is NOT \"equals\" like in math. It means: take the value on the right and put it into the box on the left.",
    {x:8.75,y:3.2,w:3.7,h:1.2,fontFace:BODY,fontSize:13.5,color:MUTE,valign:"top"});
  s.addText("You can declare and initialize in one line — that's the most common way.",
    {x:0.6,y:4.9,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("Crucial point for beginners: '=' does NOT mean 'equals'. It means 'put the right value INTO the left box'. Read 'age = 18' as 'put 18 into age'. This misunderstanding causes confusion later (e.g. a = a + 1), so plant it correctly now with the box analogy.");
}

/* ---------------- 10 — EXAMPLE PROGRAM ---------------- */
{
  const s = slide();
  header(s, "Putting It Together");
  code(s,0.6,1.8,7.7,4.4,[
    {text:"#include <iostream>",options:{color:"7FD4E0",breakLine:true}},
    {text:"#include <string>",options:{color:"7FD4E0",breakLine:true}},
    {text:"using namespace std;",options:{color:"7FD4E0",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"int main() {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    int age = 18;",options:{color:"F4C77B",breakLine:true}},
    {text:"    string name = \"Juan\";",options:{color:"F4C77B",breakLine:true}},
    {text:"    cout << name << \" is \" << age;",options:{color:"E8F4F6",breakLine:true}},
    {text:"    return 0;",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.5,1.8,4.25,2.0,DARK);
  s.addText("Output",{x:8.8,y:2.0,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:SEA});
  s.addShape("rect",{x:8.8,y:2.5,w:3.65,h:1.1,fill:{color:"000000"}});
  s.addText("Juan is 18",{x:9.0,y:2.65,w:3.3,h:0.8,fontFace:MONO,fontSize:15,color:"5AE68A",valign:"top"});
  card(s,8.5,4.0,4.25,2.2,CARD);
  s.addText("Notice",{x:8.8,y:4.2,w:3.7,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText(bullets(["We add #include <string> for text","cout can print several things with <<","Variables are reused by name"],{fontSize:13}),{x:8.8,y:4.65,w:3.65,h:1.5,valign:"top"});
  s.addNotes("Live-code this together. Point out #include <string> is needed when we use text variables. Show how cout << chains values with <<. Change the name and age live and re-run so they SEE the output change — this makes 'variable' click.");
}

/* ---------------- 11 — VALUES CAN CHANGE ---------------- */
{
  const s = slide();
  header(s, "Variables Can Change");
  s.addText("The value in a box can be replaced any time — that's why they're called \"variable\".",
    {x:0.6,y:1.7,w:12,h:0.6,fontFace:BODY,fontSize:17,color:INK});
  code(s,0.6,2.5,7.6,2.0,[
    {text:"int score = 0;   ",options:{color:"F4C77B"}},{text:"// box holds 0",options:{color:"6F9BB0",breakLine:true}},
    {text:"score = 10;      ",options:{color:"F4C77B"}},{text:"// now it holds 10",options:{color:"6F9BB0",breakLine:true}},
    {text:"score = score + 5; ",options:{color:"F4C77B"}},{text:"// now 15",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,8.45,2.5,4.3,2.0,CARD);
  s.addText("score = score + 5",{x:8.75,y:2.7,w:3.7,h:0.5,fontFace:MONO,fontSize:14,bold:true,color:AMBER});
  s.addText("Read it as: take what's in score, add 5, and put the result back into score.",
    {x:8.75,y:3.25,w:3.7,h:1.2,fontFace:BODY,fontSize:13.5,color:MUTE,valign:"top"});
  s.addText("Back to the scoreboard: each basket just updates the score variable.",
    {x:0.6,y:4.9,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("This is a gentle first taste of 'score = score + 5', which confuses beginners who read '=' as math equality. Use the box: open the score box, take out the number, add 5, put it back. Tie to the scoreboard from last week — every point updates the same box. Go slow; this cohort is weak in logical reasoning.");
}

/* ---------------- 12 — DIVIDER: DATA TYPES ---------------- */
divider("Data Types", "02", "What KIND of value each box can hold").addNotes(
  "Transition. Ask: 'Would you keep soup in the same kind of container as rice?' Different data needs different containers — that's data types.");

/* ---------------- 13 — WHAT IS A DATA TYPE ---------------- */
{
  const s = slide();
  header(s, "What is a Data Type?");
  card(s,0.6,1.8,12.15,1.5,CARD);
  s.addText("A data type tells C++ what KIND of value a variable can hold — whole number, decimal, letter, text, or true/false.",
    {x:1.0,y:1.8,w:11.4,h:1.5,fontFace:BODY,fontSize:18,bold:true,color:INK,valign:"middle"});
  s.addText("Why it matters:",{x:0.6,y:3.6,w:12,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:TEAL});
  s.addText(bullets([
    "It makes the box the right shape for the data.",
    "It lets the computer store the value correctly.",
    "It helps catch mistakes (e.g. putting text where a number belongs).",
  ]),{x:0.6,y:4.05,w:12,h:2,valign:"top"});
  s.addNotes("Analogy: containers in a kitchen. Liquid goes in a bottle, rice in a jar. Same idea — the type shapes the container to fit the data. Choosing the right type is a small decision students will make constantly, so build the habit of asking 'what KIND of value is this?'");
}

/* ---------------- 14 — DATA TYPES TABLE ---------------- */
{
  const s = slide();
  header(s, "Common C++ Data Types");
  const rows=[
    ["int","Whole numbers (no decimals)","int age = 18;"],
    ["double","Numbers with decimals","double price = 25.50;"],
    ["char","A single letter or symbol","char grade = 'A';"],
    ["string","Text (letters and words)","string name = \"Juan\";"],
    ["bool","True or false only","bool passed = true;"],
  ];
  // header row
  s.addText("TYPE",{x:0.9,y:1.7,w:2.0,h:0.4,fontFace:BODY,fontSize:12,bold:true,color:MUTE});
  s.addText("WHAT IT STORES",{x:3.1,y:1.7,w:4.0,h:0.4,fontFace:BODY,fontSize:12,bold:true,color:MUTE});
  s.addText("EXAMPLE",{x:7.6,y:1.7,w:4.5,h:0.4,fontFace:BODY,fontSize:12,bold:true,color:MUTE});
  rows.forEach((r,i)=>{
    const cy=2.15+i*0.92;
    card(s,0.6,cy,12.15,0.8,i%2?WHITE:CARD);
    s.addText(r[0],{x:0.9,y:cy,w:2.0,h:0.8,fontFace:MONO,fontSize:16,bold:true,color:TEAL,valign:"middle"});
    s.addText(r[1],{x:3.1,y:cy,w:4.3,h:0.8,fontFace:BODY,fontSize:14,color:INK,valign:"middle"});
    s.addText(r[2],{x:7.6,y:cy,w:5.0,h:0.8,fontFace:MONO,fontSize:14,color:MUTE,valign:"middle"});
  });
  s.addNotes("Screenshot-worthy reference slide. Don't just read it — for each row, ask the class for another example ('what else is a whole number? a decimal?'). Note float exists too but we'll use double for decimals to keep it simple. Watch char (single quotes) vs string (double quotes) — that's the next slide.");
}

/* ---------------- 15 — char vs string ---------------- */
{
  const s = slide();
  header(s, "Watch Out: char vs string");
  card(s,0.6,1.9,6.0,4.3,WHITE);
  s.addText("char — ONE character",{x:0.95,y:2.15,w:5.3,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:TEAL});
  s.addText("Uses SINGLE quotes ' '",{x:0.95,y:2.7,w:5.3,h:0.4,fontFace:BODY,fontSize:14,color:MUTE});
  code(s,0.95,3.2,5.1,1.0,[
    {text:"char grade = 'A';",options:{color:"F4C77B",breakLine:true}},
    {text:"char yesNo = 'Y';",options:{color:"F4C77B",breakLine:false}},
  ]);
  s.addText("Just one letter, number, or symbol.",{x:0.95,y:4.4,w:5.1,h:0.5,fontFace:BODY,fontSize:13,italic:true,color:MUTE});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("string — many characters",{x:7.3,y:2.15,w:5.3,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:AMBER});
  s.addText("Uses DOUBLE quotes \" \"",{x:7.3,y:2.7,w:5.3,h:0.4,fontFace:BODY,fontSize:14,color:MUTE});
  code(s,7.3,3.2,5.1,1.0,[
    {text:"string name = \"Juan\";",options:{color:"F4C77B",breakLine:true}},
    {text:"string city = \"Cebu\";",options:{color:"F4C77B",breakLine:false}},
  ]);
  s.addText("A word, a sentence, or any text.",{x:7.3,y:4.4,w:5.1,h:0.5,fontFace:BODY,fontSize:13,italic:true,color:MUTE});
  s.addNotes("This single-vs-double-quote rule trips up almost everyone. Memory hook: 'char' is small (one thing) → small quotes (single). 'string' is bigger (many things) → bigger quotes (double). Write a wrong example on the board (char x = \"Hi\";) and ask the class to spot why it fails.");
}

/* ---------------- 16 — CHOOSING THE RIGHT TYPE ---------------- */
{
  const s = slide();
  header(s, "Choosing the Right Type");
  const rows=[
    ["Your age","int","18"],
    ["Your allowance","double","150.75"],
    ["Your section letter","char","'A'"],
    ["Your full name","string","\"Juan Dela Cruz\""],
    ["Are you enrolled?","bool","true"],
  ];
  s.addText("DATA",{x:0.9,y:1.7,w:4,h:0.4,fontFace:BODY,fontSize:12,bold:true,color:MUTE});
  s.addText("BEST TYPE",{x:6.0,y:1.7,w:3,h:0.4,fontFace:BODY,fontSize:12,bold:true,color:MUTE});
  s.addText("EXAMPLE VALUE",{x:8.8,y:1.7,w:3.8,h:0.4,fontFace:BODY,fontSize:12,bold:true,color:MUTE});
  rows.forEach((r,i)=>{
    const cy=2.15+i*0.92;
    card(s,0.6,cy,12.15,0.8,i%2?WHITE:CARD);
    s.addText(r[0],{x:0.9,y:cy,w:5.0,h:0.8,fontFace:BODY,fontSize:15,color:INK,valign:"middle"});
    s.addText(r[1],{x:6.0,y:cy,w:2.6,h:0.8,fontFace:MONO,fontSize:15,bold:true,color:TEAL,valign:"middle"});
    s.addText(r[2],{x:8.8,y:cy,w:3.8,h:0.8,fontFace:MONO,fontSize:14,color:MUTE,valign:"middle"});
  });
  s.addNotes("Make this interactive — cover the middle column and have the class call out the best type for each row before revealing. This 'what KIND of value is this?' habit is the core skill of the lesson. Accept reasoning; if someone says double for age, discuss why int fits better.");
}

/* ---------------- 17 — DIVIDER: CONSTANTS & NAMING ---------------- */
divider("Constants & Naming", "03", "Values that never change, and how to name boxes").addNotes(
  "Transition. Ask: 'Are there numbers that should NEVER change while a program runs?' (e.g. Pi, days in a week). Those are constants.");

/* ---------------- 18 — CONSTANTS ---------------- */
{
  const s = slide();
  header(s, "Constants — Values That Don't Change");
  card(s,0.6,1.9,6.0,4.3,WHITE);
  s.addText("A constant is a box whose value is locked — it cannot change after it's set.",
    {x:0.95,y:2.15,w:5.3,h:1.3,fontFace:BODY,fontSize:18,color:INK,valign:"top"});
  s.addText("We add the word const in front.",{x:0.95,y:3.5,w:5.3,h:0.5,fontFace:BODY,fontSize:15,color:MUTE});
  code(s,0.95,4.05,5.1,1.4,[
    {text:"const double PI = 3.1416;",options:{color:"F4C77B",breakLine:true}},
    {text:"const int DAYS = 7;",options:{color:"F4C77B",breakLine:false}},
  ]);
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("When to use a constant",{x:7.3,y:2.15,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText(bullets(["Values that never change: Pi, days in a week","Fixed rates or limits","Protects the value from accidental edits"],{fontSize:14,color:INK}),{x:7.3,y:2.75,w:5.1,h:2.2,valign:"top"});
  s.addText("Tip: constants are often written in CAPITAL letters.",{x:7.3,y:5.4,w:5.1,h:0.6,fontFace:BODY,fontSize:13,italic:true,color:MUTE,valign:"top"});
  s.addNotes("Analogy: a sealed jar with a fixed label you can't refill — like Pi, which is always 3.1416. const protects a value so no one (including you) can change it by mistake. The ALL-CAPS convention is a habit that makes constants easy to spot; introduce it now.");
}

/* ---------------- 19 — NAMING BEST PRACTICES ---------------- */
{
  const s = slide();
  header(s, "Naming Variables — Best Practice");
  s.addText("How real programmers name variables so code stays easy to read:",
    {x:0.6,y:1.6,w:12,h:0.4,fontFace:BODY,fontSize:15,color:INK});
  const tips=[
    ["Make it meaningful","The name should say what it holds: studentAge, totalPrice."],
    ["Avoid vague or cryptic names","Skip x, a1, temp, data — no one can guess what they mean."],
    ["Never use reserved keywords","Not int, return, main, cout — these belong to C++."],
    ["Be consistent (camelCase)","firstName, totalScore — capitalize each new word."],
  ];
  tips.forEach((r,i)=>{
    const cy=2.1+i*1.05;
    card(s,0.6,cy,6.4,0.95,WHITE);
    badge(s,0.85,cy+0.2,0.55,[TEAL,SEA,AMBER,TEAL][i],String(i+1),i===2?DARK:WHITE);
    s.addText(r[0],{x:1.6,y:cy+0.08,w:5.3,h:0.42,fontFace:BODY,fontSize:15.5,bold:true,color:INK});
    s.addText(r[1],{x:1.6,y:cy+0.48,w:5.3,h:0.42,fontFace:BODY,fontSize:12.5,color:MUTE});
  });
  // Good vs Avoid card
  card(s,7.25,2.1,5.5,4.0,CARD);
  s.addText("Use",{x:7.6,y:2.3,w:2.4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:TEAL});
  s.addText("Avoid",{x:10.3,y:2.3,w:2.2,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:"C0392B"});
  const good=["studentAge","firstName","totalPrice","isEnrolled"];
  const bad=["x","a1","temp","1stName"];
  good.forEach((g,i)=>s.addText(g,{x:7.6,y:2.75+i*0.62,w:2.5,h:0.5,fontFace:MONO,fontSize:14,bold:true,color:INK,valign:"middle"}));
  bad.forEach((b,i)=>s.addText(b,{x:10.3,y:2.75+i*0.62,w:2.2,h:0.5,fontFace:MONO,fontSize:14,color:"92392B",valign:"middle"}));
  s.addText("Also follow the rules:  no spaces · don't start with a number · names are case-sensitive.",
    {x:7.6,y:5.35,w:4.9,h:0.65,fontFace:BODY,fontSize:12.5,italic:true,color:MUTE,valign:"top"});
  s.addNotes("Frame good names as a kindness to your future self and your teammates: 'studentAge' tells you what's inside; 'x' tells you nothing. This is how the industry actually writes code — readable names, camelCase, no cryptic abbreviations. Demo the reserved-word point: try naming a variable 'int' and show the compiler complains. Then cover a bad name on the right and ask the class to rename it well.");
}

/* ---------------- 19b — NAMING CONVENTIONS ---------------- */
{
  const s = slide();
  header(s, "Naming Conventions — 3 Common Styles");
  s.addText("Programmers follow set styles so names look consistent. The three you'll meet most:",
    {x:0.6,y:1.6,w:12,h:0.5,fontFace:BODY,fontSize:16,color:INK});
  const conv=[
    ["camelCase","First word lowercase, capitalize each word after.","firstName\ntotalScore","Variables",TEAL],
    ["PascalCase","Capitalize EVERY word, including the first.","StudentRecord\nBankAccount","Classes / types",SEA],
    ["UPPER_CASE","All capitals, words joined by underscores.","PI\nMAX_SCORE","Constants",AMBER],
  ];
  conv.forEach((c,i)=>{
    const cx=0.6+i*4.15;
    card(s,cx,2.3,3.85,4.0,WHITE);
    s.addShape("roundRect",{x:cx+0.3,y:2.6,w:3.25,h:0.7,rectRadius:0.06,fill:{color:c[4]}});
    s.addText(c[0],{x:cx+0.3,y:2.6,w:3.25,h:0.7,align:"center",valign:"middle",fontFace:MONO,fontSize:17,bold:true,color:i===2?DARK:WHITE});
    s.addText(c[1],{x:cx+0.35,y:3.5,w:3.15,h:1.0,fontFace:BODY,fontSize:13.5,color:MUTE,valign:"top"});
    code(s,cx+0.35,4.45,3.15,1.05,[{text:c[2],options:{color:"F4C77B"}}]);
    s.addText([
      {text:"Use for:  ",options:{fontFace:BODY,fontSize:13,bold:true,color:TEAL}},
      {text:c[3],options:{fontFace:BODY,fontSize:13,color:INK}},
    ],{x:cx+0.35,y:5.65,w:3.15,h:0.5,valign:"middle"});
  });
  s.addNotes("Three conventions, tied to what we've already seen: camelCase for our variables (from the last slide), UPPER_CASE for constants (from the const slide — PI, MAX_SCORE), and PascalCase, which we'll use later for classes. Pick one style and stay consistent. Don't overload beginners — the takeaway is simply 'match the style to the thing, and be consistent.'");
}

/* ---------------- 20 — COMMON MISTAKES ---------------- */
{
  const s = slide();
  header(s, "Common Mistakes to Avoid");
  const rows=[["Forgot the type: age = 18;","Add the type: int age = 18;"],["char name = \"Juan\";","Text needs string, not char"],["Used a box before giving it a value","Initialize it first"],["Missing ; at the end","Add ; like a period"]];
  s.addText("Wrong",{x:1.9,y:1.75,w:4.5,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:"C0392B"});
  s.addText("Fix",{x:8.1,y:1.75,w:4.5,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  rows.forEach((r,i)=>{
    const cy=2.25+i*1.02;
    card(s,0.6,cy,6.1,0.85,"FBEEEC");
    s.addText(r[0],{x:0.95,y:cy,w:5.5,h:0.85,fontFace:BODY,fontSize:14,color:"92392B",valign:"middle"});
    s.addText("→",{x:6.75,y:cy,w:0.55,h:0.85,fontFace:BODY,fontSize:22,bold:true,color:AMBER,align:"center",valign:"middle"});
    card(s,7.35,cy,5.4,0.85,CARD);
    s.addText(r[1],{x:7.65,y:cy,w:4.8,h:0.85,fontFace:BODY,fontSize:14,color:INK,valign:"middle"});
  });
  s.addNotes("Normalize errors again: 'You WILL hit these, and that's normal.' When a student's program fails, calmly match it to a row here. Teaching them to self-diagnose from the error message is a core skill we keep building every week.");
}

/* ---------------- 21 — HANDS ON ---------------- */
{
  const s = slide();
  header(s, "Your Turn — Student Profile");
  card(s,0.6,1.85,6.05,4.5,WHITE);
  s.addText("Task",{x:0.95,y:2.1,w:5,h:0.45,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  s.addText("Create a program that stores and displays YOUR student profile:",{x:0.95,y:2.55,w:5.4,h:0.7,fontFace:BODY,fontSize:14,color:MUTE});
  s.addText(bullets(["Name (string)","Age (int)","Allowance (double)","Section (char)","Year level (int)"],{fontSize:15}),{x:0.95,y:3.3,w:5.4,h:3,valign:"top"});
  card(s,6.85,1.85,5.9,4.5,CARD);
  s.addText("Starter",{x:7.2,y:2.1,w:5,h:0.45,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  code(s,7.2,2.6,5.25,3.4,[
    {text:"string name = \"____\";",options:{color:"F4C77B",breakLine:true}},
    {text:"int age = __;",options:{color:"F4C77B",breakLine:true}},
    {text:"double allow = __;",options:{color:"F4C77B",breakLine:true}},
    {text:"char sec = '_';",options:{color:"F4C77B",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"cout << name << endl;",options:{color:"E8F4F6",breakLine:true}},
    {text:"cout << age << endl;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  s.addNotes("All hands-on is in class; pair students who don't have a PC with a seatmate. Circulate constantly — watch for char/string quote mix-ups and missing semicolons. 'endl' just moves to a new line; mention it lightly. Have a few volunteers show their profile output on the projector.");
}

/* ---------------- 22 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Recap — What We Learned Today");
  const items=[
    ["Variable","A named box that stores a value"],
    ["Declare & initialize","int age = 18;"],
    ["Data types","int, double, char, string, bool"],
    ["char vs string","single quotes vs double quotes"],
    ["Constant","const — a value that can't change"],
    ["Naming rules","clear names, no spaces, case-sensitive"],
  ];
  const cols=2, cw=5.9, ch=1.3, x0=0.6, y0=1.75, gx=0.35, gy=0.28;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.28,cy+0.35,0.6,SEA,"✓");
    s.addText(it[0],{x:cx+1.05,y:cy+0.15,w:cw-1.2,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:INK});
    s.addText(it[1],{x:cx+1.05,y:cy+0.66,w:cw-1.2,h:0.55,fontFace:BODY,fontSize:12.5,color:MUTE});
  });
  s.addNotes("Recap by asking, not telling — point to each card and have the class supply the meaning. Active recall beats re-reading. Praise them: they can now store and label information, the foundation of every program from here on.");
}

/* ---------------- 23 — CHECKPOINT + REVIEW ---------------- */
{
  const s = slide();
  header(s, "Review & Think Deeper");
  card(s,0.6,1.6,12.15,1.15,CARD);
  badge(s,0.9,1.85,0.65,AMBER,"?",DARK);
  s.addText([
    {text:"Checkpoint:  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"What data type would you use for a price like 49.95, and why not int?",options:{color:INK,fontSize:16}},
  ],{x:1.75,y:1.6,w:10.7,h:1.15,fontFace:BODY,valign:"middle"});
  s.addText("Think deeper — discuss with a seatmate:",{x:0.7,y:2.95,w:11,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:MUTE});
  const qs=[
    "Why does a program need variables at all? What would happen without them?",
    "You need to store a phone number. Should it be an int or a string? Explain your choice.",
    "What is the difference between declaring a variable and initializing it?",
    "Why must grade use 'A' (single quotes) but name use \"Ana\" (double quotes)?",
    "When would you make something a constant instead of a normal variable?",
  ];
  card(s,0.6,3.4,12.15,3.15,WHITE);
  s.addText(qs.map((q,i)=>({text:q,options:{bullet:{indent:20},breakLine:i!==qs.length-1,paraSpaceAfter:10,fontFace:BODY,fontSize:15,color:INK}})),
    {x:1.0,y:3.65,w:11.4,h:2.7,valign:"top"});
  s.addNotes("Start with the Checkpoint (quick recall: double, because int can't hold the decimals/centavos). The five questions are think/pair/share. Q2 (phone number as string — leading zeros, not math) and Q5 target the deeper reasoning the diagnostics flagged as weak. Reward reasoning over 'correct' answers.");
}

/* ---------------- 24 — NEXT WEEK PRIMER ---------------- */
{
  const s = slide(true);
  s.addText("See You Next Week!",{x:0.8,y:1.4,w:11.7,h:0.9,fontFace:HEAD,fontSize:40,bold:true,color:WHITE});
  s.addText("Week 3 — Input / Output and Operators",{x:0.82,y:2.5,w:11.7,h:0.6,fontFace:BODY,fontSize:22,color:SEA});
  s.addText("We'll let the program ASK the user for data, and do math with it.",
    {x:0.82,y:3.2,w:11.5,h:0.6,fontFace:BODY,fontSize:16,italic:true,color:"CFE9EC"});
  card(s,0.8,4.2,11.7,2.1,"0C384A");
  s.addText("Think about this before next week:",{x:1.1,y:4.4,w:11,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"A cashier scans your items, the register adds up the prices, then it shows your total and change.\n",options:{fontSize:15,color:"E8F4F6",breakLine:true,paraSpaceAfter:8}},
    {text:"Which part is Input? Which is Process? Which is Output — and where would variables hold each value?",options:{fontSize:15,italic:true,color:"9FD9DD"}},
  ],{x:1.1,y:4.85,w:11.2,h:1.3,fontFace:BODY,valign:"top"});
  s.addNotes("End on curiosity, no home coding (not everyone has a PC). Pose the cashier scenario aloud — it maps perfectly to next week: Input (scan/prices), Process (add them), Output (total/change), all held in variables. It also reinforces the IPO frame and previews operators. Leave them feeling capable.");
}

p.writeFile({ fileName: "/sessions/magical-cool-shannon/mnt/outputs/Week02_Variables_and_Data_Types.pptx" }).then(f=>console.log("WROTE", f, "slides:", n));
