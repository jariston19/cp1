const pptxgen = require("pptxgenjs");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "ITC 12";
p.title = "Computer Programming 1 - Week 7";

const DARK = "04293A", TEAL = "046E8F", SEA = "0F9D9D", AMBER = "F4A81D";
const INK = "1F3540", MUTE = "6A7C84", WHITE = "FFFFFF";
const CARD = "F2F8F9", LINEC = "D8E6EA", CODEBG = "062A3A", RED = "C0392B", REDBG = "FBEEEC", REDINK = "92392B", GREEN = "1E7B4F";
const HEAD = "Cambria", BODY = "Calibri", MONO = "Courier New";
const WK = "W7";

let n = 0;
function slide(dark) {
  n++;
  const s = p.addSlide();
  s.background = { color: dark ? DARK : WHITE };
  if (!dark) {
    s.addText("ITC 12 · Computer Programming 1 · Week 7", { x:0.5, y:7.08, w:8, h:0.3, fontFace:BODY, fontSize:9, color:MUTE });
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

/* ---------------- 1 — TITLE ---------------- */
{
  const s = slide(true);
  s.addText("COMPUTER PROGRAMMING 1", { x:0.8, y:1.5, w:11.7, h:0.6, fontFace:BODY, fontSize:18, color:SEA, charSpacing:3 });
  s.addText("Functions", { x:0.8, y:2.05, w:11.7, h:1.3, fontFace:HEAD, fontSize:52, bold:true, color:WHITE });
  s.addText("Week 7 — Package steps into reusable, named blocks",
    { x:0.82, y:3.45, w:11.7, h:0.6, fontFace:BODY, fontSize:18, italic:true, color:"CFE9EC" });
  badge(s, 0.85, 4.65, 0.55, AMBER, "7", DARK);
  s.addText("Write it once, give it a name, use it as many times as you like.",
    { x:1.55, y:4.65, w:10.8, h:0.55, fontFace:BODY, fontSize:15, color:"9FD9DD", valign:"middle" });
  s.addText("Southland College · School of Engineering, Computer Studies and Architecture",
    { x:0.82, y:6.6, w:11.7, h:0.4, fontFace:BODY, fontSize:12, color:"7FB6BC" });
  s.addNotes("INSTRUCTOR NOTE (cohort): This week is about MODULAR thinking (CLO 2), not just syntax. Emphasize the WHY — reuse, readable code, easy to fix. Open with the microwave 'Popcorn' button from last week: one name, many steps, press anytime. Keep code examples tiny; the big idea is bundling steps under a name.");
}

/* ---------------- 2 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Last Meeting — Quick Recap");
  const items=[
    ["if","run a block only when true"],
    ["if - else","one path or the other"],
    ["else if chain","many cases; first true wins"],
    ["&& || !","combine conditions"],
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
    {text:"The microwave's \"Popcorn\" button runs many steps from ONE press. How can our program do the same — one name, many steps?",options:{color:INK,fontSize:16}},
  ],{x:1.85,y:4.95,w:10.6,h:1.4,fontFace:BODY,valign:"middle"});
  s.addNotes("Quick recall of conditionals. Then the microwave warm-up leads straight into functions: one button (name) triggers a whole routine (block of code). That's exactly what a function is.");
}

/* ---------------- 3 — OBJECTIVES ---------------- */
{
  const s = slide();
  header(s, "Today's Learning Objectives");
  card(s,0.6,1.7,7.7,4.9,WHITE);
  s.addText("By the end of this meeting, you will be able to:", {x:0.95,y:1.95,w:7,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  const objs=[
    "Explain what a function is and why programs use them.",
    "Define and call functions, including void functions.",
    "Pass information in with parameters and send a result back with return.",
    "Write a function prototype to declare a function before main().",
    "Explain how functions make code reusable and maintainable.",
  ];
  s.addText(bullets(objs,{fontSize:15,color:INK,paraSpaceAfter:11}), {x:0.95,y:2.5,w:7,h:3.9,valign:"top"});
  card(s,8.6,1.7,4.2,4.9,CARD);
  s.addText("Curriculum Alignment",{x:8.9,y:1.95,w:3.6,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  badge(s,8.9,2.55,0.7,AMBER,"CLO 2",DARK);
  s.addText([
    {text:"CLO 2\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain the importance of modular programming practices in writing readable, organized, and maintainable programs.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:9.75,y:2.5,w:2.85,h:1.7,valign:"top",fontFace:BODY});
  s.addText([
    {text:"Week 7 ILO\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain the importance of functions as a modular programming practice for readable, reusable, and maintainable programs.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:8.9,y:4.4,w:3.7,h:2.0,valign:"top",fontFace:BODY});
  s.addNotes("Note this week shifts to CLO 2 — the 'good habits' outcome. It's not just how to write a function, but WHY functions make programs better. Keep pointing at reuse and maintainability throughout.");
}

/* ---------------- 4 — THE PROBLEM ---------------- */
{
  const s = slide();
  header(s, "The Problem: Repeating Yourself");
  card(s,0.6,1.85,6.5,4.4,REDBG);
  s.addText("Without functions",{x:0.95,y:2.1,w:5.5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:RED});
  code(s,0.95,2.55,5.9,2.6,[
    {text:"cout << \"====================\";",options:{color:"F6A5A0",breakLine:true}},
    {text:"cout << \"   WELCOME!   \";",options:{color:"F6A5A0",breakLine:true}},
    {text:"cout << \"====================\";",options:{color:"F6A5A0",breakLine:true}},
    {text:"// ...and again on page 2",options:{color:"F6A5A0",breakLine:true}},
    {text:"// ...and again on page 3",options:{color:"F6A5A0",breakLine:false}},
  ]);
  s.addText("The same lines, copied over and over. Change one, and you must fix them ALL.",
    {x:0.95,y:5.35,w:5.9,h:0.8,fontFace:BODY,fontSize:13.5,color:REDINK,valign:"top"});
  card(s,7.35,1.85,5.4,4.4,CARD);
  s.addText("The idea",{x:7.65,y:2.1,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:TEAL});
  s.addText("What if we could write those steps ONCE, give them a name like showBanner, and just say the name whenever we need them?",
    {x:7.65,y:2.6,w:4.8,h:1.8,fontFace:BODY,fontSize:16,color:INK,valign:"top"});
  s.addText("That's a function.",{x:7.65,y:4.5,w:4.8,h:0.6,fontFace:BODY,fontSize:18,bold:true,italic:true,color:AMBER});
  s.addNotes("Show the pain first: repeated code is tedious AND risky — one change means editing every copy, and you'll miss one. Functions solve this. This motivation matters more than syntax; let the problem sink in before the solution.");
}

/* ---------------- 5 — DIVIDER: WHAT IS A FUNCTION ---------------- */
divider("What is a Function?", "01", "A named block of code that does one task").addNotes(
  "Define it simply, tie back to the microwave button and the showBanner idea.");

/* ---------------- 6 — DEFINITION ---------------- */
{
  const s = slide();
  header(s, "What is a Function?");
  card(s,0.6,1.8,6.0,4.5,WHITE);
  s.addText("A function is a named block of code that performs one specific task.",
    {x:0.95,y:2.1,w:5.3,h:1.3,fontFace:BODY,fontSize:19,color:INK,valign:"top"});
  s.addText("You define it once, then call it (run it) by its name — as often as you like.",
    {x:0.95,y:3.4,w:5.3,h:1.3,fontFace:BODY,fontSize:16,color:MUTE,valign:"top"});
  s.addText("You already use one every program: main()!",
    {x:0.95,y:4.9,w:5.3,h:0.9,fontFace:BODY,fontSize:15,italic:true,bold:true,color:TEAL,valign:"top"});
  card(s,6.95,1.8,5.8,4.5,CARD);
  s.addText("Analogy: kitchen appliances",{x:7.3,y:2.05,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText([
    {text:"A blender has one button labeled \"Blend\".\n\n",options:{fontSize:15,color:INK,breakLine:true}},
    {text:"You don't rebuild the motor each time — you press the button, it does its job, and you get back to cooking.\n\n",options:{fontSize:15,color:MUTE,breakLine:true}},
    {text:"A function is that button for your code.",options:{fontSize:15,bold:true,color:INK}},
  ],{x:7.3,y:2.6,w:5.1,h:3.5,fontFace:BODY,valign:"top"});
  s.addNotes("Reassure them they already know a function — main() is one. A function = a labeled button that runs a bundle of steps. Press it (call it) whenever; the details stay hidden inside. Keep leaning on appliance buttons.");
}

/* ---------------- 7 — ANATOMY ---------------- */
{
  const s = slide();
  header(s, "The Parts of a Function");
  code(s,0.6,1.9,7.6,1.5,[
    {text:"int add(int a, int b) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    return a + b;",options:{color:"F4C77B",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  const parts=[
    ["int","return type","the kind of value it gives back",TEAL],
    ["add","name","what we call it",SEA],
    ["(int a, int b)","parameters","the inputs it needs",AMBER],
    ["{ return a + b; }","body","the work it does",INK],
  ];
  parts.forEach((r,i)=>{
    const cy=3.7+i*0.72;
    s.addText(r[0],{x:0.7,y:cy,w:3.7,h:0.6,fontFace:MONO,fontSize:14,bold:true,color:r[3],valign:"middle"});
    s.addText(r[1],{x:4.5,y:cy,w:2.5,h:0.6,fontFace:BODY,fontSize:15,bold:true,color:INK,valign:"middle"});
    s.addText(r[2],{x:7.1,y:cy,w:5.6,h:0.6,fontFace:BODY,fontSize:14,color:MUTE,valign:"middle"});
  });
  s.addNotes("Name the four parts slowly, pointing at the code: return type, name, parameters, body. Use void as the return type when a function gives nothing back (next slides). Don't expect memorization yet — just recognition of the shape.");
}

/* ---------------- 8 — DEFINE & CALL ---------------- */
{
  const s = slide();
  header(s, "Define It, Then Call It");
  code(s,0.6,1.85,7.7,4.2,[
    {text:"#include <iostream>",options:{color:"7FD4E0",breakLine:true}},
    {text:"using namespace std;",options:{color:"7FD4E0",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"void greet() {          ",options:{color:"E8F4F6"}},{text:"// define",options:{color:"6F9BB0",breakLine:true}},
    {text:"    cout << \"Hello there!\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"int main() {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    greet();            ",options:{color:"F4C77B"}},{text:"// call",options:{color:"6F9BB0",breakLine:true}},
    {text:"    return 0;",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.5,1.85,4.25,2.1,DARK);
  s.addText("Output",{x:8.8,y:2.05,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:SEA});
  s.addShape("rect",{x:8.8,y:2.55,w:3.65,h:1.2,fill:{color:"000000"}});
  s.addText("Hello there!",{x:9.0,y:2.7,w:3.4,h:0.9,fontFace:MONO,fontSize:15,color:"5AE68A",valign:"top"});
  card(s,8.5,4.1,4.25,1.95,CARD);
  s.addText("Two steps",{x:8.8,y:4.25,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:AMBER});
  s.addText(bullets(["Define: describe the function once","Call: run it by name + ( )"],{fontSize:13.5}),{x:8.8,y:4.7,w:3.65,h:1.3,valign:"top"});
  s.addNotes("Two clear steps: DEFINE (write greet once) and CALL (greet(); runs it). The empty ( ) are required even with no inputs. void means it returns nothing — it just does its job. Live-code and call greet() twice to show reuse.");
}

/* ---------------- 9 — HOW A CALL FLOWS ---------------- */
{
  const s = slide();
  header(s, "What Happens When You Call");
  const steps=[
    ["1","main() runs and reaches greet();"],
    ["2","the program jumps INTO greet()"],
    ["3","greet() does its work"],
    ["4","control returns to main(), next line"],
  ];
  steps.forEach((r,i)=>{
    const cy=1.95+i*1.1;
    badge(s,0.8,cy,0.75,[TEAL,SEA,AMBER,TEAL][i],r[0],i===2?DARK:WHITE);
    card(s,1.8,cy-0.03,10.9,0.95,i%2?WHITE:CARD);
    s.addText(r[1],{x:2.15,y:cy-0.03,w:10.3,h:0.95,fontFace:BODY,fontSize:16,color:INK,valign:"middle"});
  });
  s.addText("The program always comes BACK to where it left off. Think of it as a quick errand.",
    {x:0.6,y:6.4,w:12,h:0.45,fontFace:BODY,fontSize:14,italic:true,color:TEAL,align:"center"});
  s.addNotes("The mental model: a call is a quick errand. main() pauses, the program goes and does the function, then comes right back to the next line in main(). Trace this with a finger. Understanding 'it comes back' prevents a lot of confusion.");
}

/* ---------------- 10 — DIVIDER: PARAMS & RETURN ---------------- */
divider("Parameters & Return", "02", "Give a function inputs, get a result back").addNotes(
  "Functions get more useful when we feed them data and get answers back — the Input and Output of a function.");

/* ---------------- 11 — PARAMETERS ---------------- */
{
  const s = slide();
  header(s, "Parameters — Inputs to a Function");
  code(s,0.6,1.85,7.7,2.6,[
    {text:"void greet(string name) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << \"Hi, \" << name;",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:true}},
    {text:"greet(\"Juan\");   ",options:{color:"F4C77B"}},{text:"// Hi, Juan",options:{color:"6F9BB0",breakLine:true}},
    {text:"greet(\"Ana\");    ",options:{color:"F4C77B"}},{text:"// Hi, Ana",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,8.5,1.85,4.25,2.6,CARD);
  s.addText("Same function, different input",{x:8.8,y:2.05,w:3.9,h:0.7,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText("The parameter name is a box the caller fills. Give \"Juan\" and it greets Juan; give \"Ana\" and it greets Ana.",
    {x:8.8,y:2.75,w:3.7,h:1.7,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  s.addText("Parameters let ONE function handle MANY situations — that's the power of reuse.",
    {x:0.6,y:4.75,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("Parameters are the function's inputs — like the time you set on a microwave. Same greet function, but the name box gets filled differently each call. This is the reuse story: one definition, many uses. Emphasize that connection to CLO 2.");
}

/* ---------------- 12 — RETURN ---------------- */
{
  const s = slide();
  header(s, "return — Sending a Result Back");
  code(s,0.6,1.85,7.7,3.0,[
    {text:"int add(int a, int b) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    return a + b;",options:{color:"F4C77B",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"int sum = add(3, 4);  ",options:{color:"F4C77B"}},{text:"// sum is 7",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,8.5,1.85,4.25,3.0,CARD);
  s.addText("return gives back a value",{x:8.8,y:2.05,w:3.9,h:0.7,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"add(3, 4) becomes 7,\n",options:{fontSize:14,color:INK,breakLine:true,paraSpaceAfter:6}},
    {text:"and we store it in sum.\n\n",options:{fontSize:14,color:INK,breakLine:true}},
    {text:"The return type (int) says what kind of value comes back.",options:{fontSize:13.5,color:MUTE}},
  ],{x:8.8,y:2.75,w:3.7,h:2.0,fontFace:BODY,valign:"top"});
  s.addText("A function can take inputs (parameters) and give one output (return) — just like Input → Process → Output.",
    {x:0.6,y:5.15,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("return hands a value back to whoever called. add(3,4) 'becomes' 7 and can be stored or printed. Tie to IPO: parameters are the function's input, the body is its process, return is its output. That callback grounds a new idea in a familiar frame.");
}

/* ---------------- 13 — VOID vs VALUE ---------------- */
{
  const s = slide();
  header(s, "Two Kinds of Functions");
  card(s,0.6,1.9,6.0,4.3,WHITE);
  s.addText("void — does a job, returns nothing",{x:0.95,y:2.15,w:5.3,h:0.6,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  code(s,0.95,2.8,5.1,1.4,[
    {text:"void greet() {",options:{color:"E8F4F6",breakLine:true}},
    {text:"  cout << \"Hi!\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  s.addText("Used for actions — printing, showing a menu.",{x:0.95,y:4.35,w:5.1,h:0.6,fontFace:BODY,fontSize:13.5,italic:true,color:MUTE});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("returns a value — gives an answer",{x:7.3,y:2.15,w:5.3,h:0.6,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  code(s,7.3,2.8,5.1,1.4,[
    {text:"int square(int x) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"  return x * x;",options:{color:"F4C77B",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  s.addText("Used for calculations — give data, get a result.",{x:7.3,y:4.35,w:5.1,h:0.6,fontFace:BODY,fontSize:13.5,italic:true,color:MUTE});
  s.addNotes("Simple split: void = 'go do something' (no answer needed); a return type = 'go compute and bring back an answer'. Ask the class which kind they'd use for: printing a banner (void) vs computing a total (returns a value).");
}

/* ---------------- 14 — WORKED PROGRAM ---------------- */
{
  const s = slide();
  header(s, "Putting It Together");
  code(s,0.6,1.8,7.7,4.4,[
    {text:"#include <iostream>",options:{color:"7FD4E0",breakLine:true}},
    {text:"using namespace std;",options:{color:"7FD4E0",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"int add(int a, int b) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    return a + b;",options:{color:"F4C77B",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:true}},
    {text:"int main() {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    int x = add(5, 3);",options:{color:"F4C77B",breakLine:true}},
    {text:"    cout << \"Sum: \" << x;",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.5,1.8,4.25,2.1,DARK);
  s.addText("Output",{x:8.8,y:2.0,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:SEA});
  s.addShape("rect",{x:8.8,y:2.5,w:3.65,h:1.2,fill:{color:"000000"}});
  s.addText("Sum: 8",{x:9.0,y:2.65,w:3.4,h:0.9,fontFace:MONO,fontSize:15,color:"5AE68A",valign:"top"});
  card(s,8.5,4.05,4.25,2.15,CARD);
  s.addText("Trace it",{x:8.8,y:4.2,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:AMBER});
  s.addText([
    {text:"add(5, 3) → 8\n",options:{fontSize:13.5,color:GREEN,breakLine:true,paraSpaceAfter:4}},
    {text:"stored in x\n",options:{fontSize:13.5,color:INK,breakLine:true,paraSpaceAfter:4}},
    {text:"printed as Sum: 8",options:{fontSize:13.5,color:INK}},
  ],{x:8.8,y:4.65,w:3.65,h:1.4,fontFace:BODY,valign:"top"});
  s.addNotes("Live-code and trace: call add(5,3), it returns 8, we store and print it. Note the function is defined ABOVE main so it's known when called — the next section covers that ordering. Run it; change the numbers.");
}

/* ---------------- 15 — DIVIDER: WHY ---------------- */
divider("Why Functions Matter", "03", "The real reason: better, cleaner programs").addNotes(
  "This is the CLO 2 heart of the lesson — functions aren't just convenient, they make code readable and maintainable.");

/* ---------------- 16 — BENEFITS ---------------- */
{
  const s = slide();
  header(s, "Four Big Wins");
  const b=[
    ["Reusable","Write once, call it anywhere — no copy-paste.",TEAL],
    ["Readable","main() reads like a summary of named steps.",SEA],
    ["Maintainable","Fix a bug in ONE place, not ten copies.",AMBER],
    ["Modular","Break a big problem into small, clear pieces.",TEAL],
  ];
  const cols=2, cw=5.9, ch=2.0, x0=0.6, y0=1.85, gx=0.35, gy=0.3;
  b.forEach((r,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.35,cy+0.55,0.85,r[2],String(i+1),i===1?DARK:WHITE);
    s.addText(r[0],{x:cx+1.4,y:cy+0.35,w:cw-1.6,h:0.55,fontFace:BODY,fontSize:20,bold:true,color:INK});
    s.addText(r[1],{x:cx+1.4,y:cy+0.95,w:cw-1.6,h:0.9,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  });
  s.addNotes("This slide IS the lesson's point. Spend time here. 'DRY — Don't Repeat Yourself' is the professional motto. Reusable and Maintainable are the biggest wins for real projects: one fix updates every use. Tie each back to the repeated-code pain from slide 4.");
}

/* ---------------- 17 — BEFORE / AFTER ---------------- */
{
  const s = slide();
  header(s, "Cleaner Code with Functions");
  card(s,0.6,1.9,6.0,4.3,REDBG);
  s.addText("Before — cluttered main()",{x:0.95,y:2.1,w:5.3,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:RED});
  code(s,0.95,2.55,5.1,3.0,[
    {text:"cout << \"====\";",options:{color:"F6A5A0",breakLine:true}},
    {text:"cout << \"MENU\";",options:{color:"F6A5A0",breakLine:true}},
    {text:"cout << \"====\";",options:{color:"F6A5A0",breakLine:true}},
    {text:"// 20 more lines...",options:{color:"F6A5A0",breakLine:true}},
    {text:"// hard to read",options:{color:"F6A5A0",breakLine:false}},
  ]);
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("After — main() reads clearly",{x:7.3,y:2.1,w:5.3,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:GREEN});
  code(s,7.3,2.55,5.1,3.0,[
    {text:"showMenu();",options:{color:"F4C77B",breakLine:true}},
    {text:"int c = getChoice();",options:{color:"F4C77B",breakLine:true}},
    {text:"processOrder(c);",options:{color:"F4C77B",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"// easy to follow!",options:{color:"9FE0B0",breakLine:false}},
  ]);
  s.addNotes("Powerful comparison: the 'after' main() reads like plain English — show the menu, get the choice, process the order. The details hide inside well-named functions. Good function names make code self-explaining. This is what 'readable and maintainable' looks like in practice.");
}

/* ---------------- 18a — DEFINE BEFORE USE ---------------- */
{
  const s = slide();
  header(s, "Order: Define Before You Use");
  card(s,0.6,1.9,6.0,4.3,WHITE);
  s.addText("C++ reads top to bottom. A function must be KNOWN before it is called.",
    {x:0.95,y:2.15,w:5.3,h:1.2,fontFace:BODY,fontSize:17,color:INK,valign:"top"});
  s.addText("Two ways to make sure of that:",{x:0.95,y:3.4,w:5.3,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:TEAL});
  s.addText(bullets(["Define the whole function ABOVE main(), or","Put a prototype on top, define below main()"],{fontSize:15}),{x:0.95,y:3.85,w:5.3,h:1.6,valign:"top"});
  card(s,6.95,1.9,5.8,4.3,REDBG);
  s.addText("This fails",{x:7.3,y:2.15,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:RED});
  code(s,7.3,2.6,5.1,2.2,[
    {text:"int main() {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    greet();  ",options:{color:"F6A5A0"}},{text:"// unknown yet!",options:{color:"F6A5A0",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:true}},
    {text:"void greet() { ... }",options:{color:"F6A5A0",breakLine:false}},
  ]);
  s.addText("main() calls greet before C++ has seen it — error.",{x:7.3,y:4.95,w:5.1,h:0.8,fontFace:BODY,fontSize:13,italic:true,color:REDINK,valign:"top"});
  s.addNotes("The core rule: a function must be known before it's called. Easiest fix — define above main(). But when you want main() at the top for readability, you use a prototype (next slide). Show the failing example: calling greet() before it's defined gives a 'not declared' error.");
}

/* ---------------- 18b — FUNCTION PROTOTYPES ---------------- */
{
  const s = slide();
  header(s, "Function Prototypes");
  s.addText("A prototype announces a function at the top, so you can define it BELOW main().",
    {x:0.6,y:1.55,w:12,h:0.4,fontFace:BODY,fontSize:15,color:INK});
  code(s,0.6,2.05,7.7,4.2,[
    {text:"int add(int a, int b);   ",options:{color:"E8F4F6"}},{text:"// prototype",options:{color:"6F9BB0",breakLine:true}},
    {text:"void greet();            ",options:{color:"E8F4F6"}},{text:"// prototype",options:{color:"6F9BB0",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"int main() {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    greet();",options:{color:"F4C77B",breakLine:true}},
    {text:"    cout << add(5, 3);",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"void greet() {          ",options:{color:"E8F4F6"}},{text:"// definition",options:{color:"6F9BB0",breakLine:true}},
    {text:"    cout << \"Hi!\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:true}},
    {text:"int add(int a, int b) { return a + b; }",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.5,2.05,4.25,4.2,CARD);
  s.addText("What is a prototype?",{x:8.8,y:2.25,w:3.9,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText("The function's return type, name, and parameters — ending in a semicolon, with NO body.",
    {x:8.8,y:2.7,w:3.7,h:1.2,fontFace:BODY,fontSize:13.5,color:MUTE,valign:"top"});
  s.addText("Why use it?",{x:8.8,y:3.95,w:3.9,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:TEAL});
  s.addText([
    {text:"Keeps main() at the top and readable\n",options:{fontSize:13,color:INK,breakLine:true,paraSpaceAfter:5}},
    {text:"C++ knows the function exists before it's called\n",options:{fontSize:13,color:INK,breakLine:true,paraSpaceAfter:5}},
    {text:"Works for any function — void or returning a value",options:{fontSize:13,color:INK}},
  ],{x:8.8,y:4.4,w:3.7,h:1.8,fontFace:BODY,valign:"top"});
  s.addNotes("A prototype is a promise: 'this function exists, here's its shape — the body comes later.' It's the same first line as the definition, but ending with a semicolon and no { }. This lets main() sit at the top (readable) with definitions below. Point out both prototypes end in ; — that's the tell. Note it works for void greet() too, not just value-returning functions.");
}

/* ---------------- 19 — COMMON MISTAKES ---------------- */
{
  const s = slide();
  header(s, "Common Mistakes to Avoid");
  const rows=[["Forgot the return type","Start with int, double, void, …"],["add(5); when it needs two","Pass all parameters: add(5, 3)"],["Non-void function has no return","Add a return with the value"],["Called a function defined below main","Define it above main() (or prototype)"]];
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
  s.addNotes("The argument-count mismatch and the missing-return are the frequent ones. Remind them the number and types of arguments must match the parameters. Match a stuck student's error to a row so they self-diagnose.");
}

/* ---------------- 20 — HANDS ON ---------------- */
{
  const s = slide();
  header(s, "Your Turn — Build Two Functions");
  card(s,0.6,1.85,6.05,4.5,WHITE);
  s.addText("Task",{x:0.95,y:2.1,w:5,h:0.45,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  s.addText(bullets([
    "Write greet(string name) that prints a hello.",
    "Write int square(int n) that returns n * n.",
    "From main(): greet with your name.",
    "Print square(6) using cout.",
  ],{fontSize:14.5}),{x:0.95,y:2.55,w:5.4,h:3.2,valign:"top"});
  card(s,6.85,1.85,5.9,4.5,CARD);
  s.addText("Starter",{x:7.2,y:2.05,w:5,h:0.45,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  code(s,7.2,2.55,5.25,3.5,[
    {text:"void greet(string name) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << \"Hi, \" << name;",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:true}},
    {text:"int square(int n) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    // return n * n;",options:{color:"6F9BB0",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  s.addNotes("Hands-on in class; pair students without a PC. Watch for: functions defined below main, missing return in square, and calling square without using/printing its result. Fast finishers: add int cube(int n) or a function that returns the larger of two numbers using an if.");
}

/* ---------------- 21 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Recap — What We Learned Today");
  const items=[
    ["Function","named block that does one task"],
    ["Define & call","write once, run by name + ( )"],
    ["Parameters","inputs you pass in"],
    ["return","the result sent back"],
    ["void vs value","an action vs an answer"],
    ["Why it matters","reusable · readable · maintainable"],
  ];
  const cols=2, cw=5.9, ch=1.3, x0=0.6, y0=1.75, gx=0.35, gy=0.28;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.28,cy+0.35,0.6,SEA,"✓");
    s.addText(it[0],{x:cx+1.05,y:cy+0.15,w:cw-1.2,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:INK});
    s.addText(it[1],{x:cx+1.05,y:cy+0.66,w:cw-1.2,h:0.55,fontFace:BODY,fontSize:12.5,color:MUTE});
  });
  s.addNotes("Recap by asking. End on the WHY (bottom-right card): functions make code reusable, readable, maintainable — the CLO 2 message. Praise them: they can now organize code into clean, named building blocks.");
}

/* ---------------- 22 — CHECKPOINT + REVIEW ---------------- */
{
  const s = slide();
  header(s, "Review & Think Deeper");
  card(s,0.6,1.6,12.15,1.15,CARD);
  badge(s,0.9,1.85,0.65,AMBER,"?",DARK);
  s.addText([
    {text:"Checkpoint:  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"What is the difference between a parameter and a return value?",options:{color:INK,fontSize:16}},
  ],{x:1.75,y:1.6,w:10.7,h:1.15,fontFace:BODY,valign:"middle"});
  s.addText("Think deeper — discuss with a seatmate:",{x:0.7,y:2.95,w:11,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:MUTE});
  const qs=[
    "Why is copying the same code 5 times worse than one function called 5 times?",
    "Would you use void or a return value for: (a) printing a receipt, (b) computing a total?",
    "How does a function relate to Input → Process → Output?",
    "How can good function names make a program easier to read?",
    "Give a real app task you could turn into its own function.",
  ];
  card(s,0.6,3.4,12.15,3.15,WHITE);
  s.addText(qs.map((q,i)=>({text:q,options:{bullet:{indent:20},breakLine:i!==qs.length-1,paraSpaceAfter:10,fontFace:BODY,fontSize:15,color:INK}})),
    {x:1.0,y:3.65,w:11.4,h:2.7,valign:"top"});
  s.addNotes("Checkpoint first (parameter = input going in; return = result coming out). Questions are think/pair/share. Q1 and Q4 target the CLO 2 reasoning — why functions matter for maintainability and readability. Q3 reinforces the IPO frame. Reward reasoning.");
}

/* ---------------- 23 — NEXT WEEK PRIMER ---------------- */
{
  const s = slide(true);
  s.addText("See You Next Week!",{x:0.8,y:1.4,w:11.7,h:0.9,fontFace:HEAD,fontSize:40,bold:true,color:WHITE});
  s.addText("Week 8 — Loops",{x:0.82,y:2.5,w:11.7,h:0.6,fontFace:BODY,fontSize:22,color:SEA});
  s.addText("We'll make the program repeat steps automatically — without copying code.",
    {x:0.82,y:3.2,w:11.5,h:0.6,fontFace:BODY,fontSize:16,italic:true,color:"CFE9EC"});
  card(s,0.8,4.2,11.7,2.1,"0C384A");
  s.addText("Think about this before next week:",{x:1.1,y:4.4,w:11,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"A teacher needs to greet all 60 students by number: \"Student 1… Student 2… Student 3…\" up to 60.\n",options:{fontSize:15,color:"E8F4F6",breakLine:true,paraSpaceAfter:8}},
    {text:"Writing 60 cout lines would be exhausting. How could a program repeat one step 60 times on its own?",options:{fontSize:15,italic:true,color:"9FD9DD"}},
  ],{x:1.1,y:4.85,w:11.2,h:1.3,fontFace:BODY,valign:"top"});
  s.addNotes("End on curiosity, no home coding. The 60-students scenario previews loops: repeating a step many times without copy-paste — the natural next step after functions (which handled reuse of a block, loops handle repetition of a block). Leave them feeling capable.");
}

p.writeFile({ fileName: "/sessions/magical-cool-shannon/mnt/outputs/Week07_Functions.pptx" }).then(f=>console.log("WROTE", f, "slides:", n));
