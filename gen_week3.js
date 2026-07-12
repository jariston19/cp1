const pptxgen = require("pptxgenjs");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "ITC 12";
p.title = "Computer Programming 1 - Week 3";

const DARK = "04293A", TEAL = "046E8F", SEA = "0F9D9D", AMBER = "F4A81D";
const INK = "1F3540", MUTE = "6A7C84", WHITE = "FFFFFF";
const CARD = "F2F8F9", LINEC = "D8E6EA", CODEBG = "062A3A", RED = "C0392B", REDBG = "FBEEEC", REDINK = "92392B";
const HEAD = "Cambria", BODY = "Calibri", MONO = "Courier New";
const WK = "W3";

let n = 0;
function slide(dark) {
  n++;
  const s = p.addSlide();
  s.background = { color: dark ? DARK : WHITE };
  if (!dark) {
    s.addText("ITC 12 · Computer Programming 1 · Week 3", { x:0.5, y:7.08, w:8, h:0.3, fontFace:BODY, fontSize:9, color:MUTE });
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
// simple operator/table row renderer
function table(s, cols, rows, x, y, w, rowH) {
  // header
  let cx = x;
  cols.forEach(c=>{ s.addText(c.label,{x:cx+0.3,y:y,w:c.w-0.3,h:0.4,fontFace:BODY,fontSize:12,bold:true,color:MUTE}); cx+=c.w; });
  rows.forEach((r,i)=>{
    const ry=y+0.45+i*rowH;
    card(s,x,ry,w,rowH-0.12,i%2?WHITE:CARD);
    let ccx=x;
    r.forEach((cell,j)=>{
      s.addText(cell.t,{x:ccx+0.3,y:ry,w:cols[j].w-0.35,h:rowH-0.12,fontFace:cell.mono?MONO:BODY,fontSize:cell.sz||14,bold:cell.bold,color:cell.color||INK,valign:"middle"});
      ccx+=cols[j].w;
    });
  });
}

/* ---------------- 1 — TITLE ---------------- */
{
  const s = slide(true);
  s.addText("COMPUTER PROGRAMMING 1", { x:0.8, y:1.5, w:11.7, h:0.6, fontFace:BODY, fontSize:18, color:SEA, charSpacing:3 });
  s.addText("Input / Output and Operators", { x:0.8, y:2.1, w:11.7, h:1.3, fontFace:HEAD, fontSize:48, bold:true, color:WHITE });
  s.addText("Week 3 — Talk to the user, and let the program do the math",
    { x:0.82, y:3.5, w:11.7, h:0.6, fontFace:BODY, fontSize:18, italic:true, color:"CFE9EC" });
  badge(s, 0.85, 4.7, 0.55, AMBER, "3", DARK);
  s.addText("cin asks for data · operators work on it · cout shows the result.",
    { x:1.55, y:4.7, w:10.8, h:0.55, fontFace:BODY, fontSize:15, color:"9FD9DD", valign:"middle" });
  s.addText("Southland College · School of Engineering, Computer Studies and Architecture",
    { x:0.82, y:6.6, w:11.7, h:0.4, fontFace:BODY, fontSize:12, color:"7FB6BC" });
  s.addNotes("INSTRUCTOR NOTE (cohort): Low Preparedness group — math ~42%, logical reasoning weakest. Go slow on integer division, modulo, and especially = vs ==. Use everyday examples for logical operators (AND/OR/NOT). Open by cashing in last week's cashier scenario: today the program finally takes Input (cin), does the Process (operators), and shows Output (cout).");
}

/* ---------------- 2 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Last Meeting — Quick Recap");
  const items=[
    ["Variable","A named box that stores a value"],
    ["Data types","int, double, char, string, bool"],
    ["Declare & initialize","int age = 18;"],
    ["Good names","meaningful, camelCase, no keywords"],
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
    {text:"In the cashier example, which values were Input, and where did the program keep them? Today we make the program actually ASK for those values.",options:{color:INK,fontSize:16}},
  ],{x:1.85,y:4.95,w:10.6,h:1.4,fontFace:BODY,valign:"middle"});
  s.addNotes("Active recall — point at each card, class fills the meaning. Then the cashier warm-up bridges in: last week we could store data only if WE typed it in the code. Today the program asks the user for it while running. That's cin.");
}

/* ---------------- 3 — OBJECTIVES ---------------- */
{
  const s = slide();
  header(s, "Today's Learning Objectives");
  card(s,0.6,1.7,7.7,4.9,WHITE);
  s.addText("By the end of this meeting, you will be able to:", {x:0.95,y:1.95,w:7,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  const objs=[
    "Use cout to show output and cin to read input from the user.",
    "Use arithmetic operators: + , - , * , / , and % .",
    "Explain integer division and the remainder operator (%).",
    "Use assignment operators (= , += , -= , …).",
    "Use relational and logical operators to compare and combine conditions.",
  ];
  s.addText(bullets(objs,{fontSize:15,color:INK,paraSpaceAfter:11}), {x:0.95,y:2.5,w:7,h:3.9,valign:"top"});
  card(s,8.6,1.7,4.2,4.9,CARD);
  s.addText("Curriculum Alignment",{x:8.9,y:1.95,w:3.6,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  badge(s,8.9,2.55,0.7,AMBER,"CLO 1",DARK);
  s.addText([
    {text:"CLO 1\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain fundamental computing concepts, math operations, and logical reasoning in basic C++ programs.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:9.75,y:2.5,w:2.85,h:1.5,valign:"top",fontFace:BODY});
  s.addText([
    {text:"Week 3 ILO\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain the use of input/output statements and arithmetic, relational, logical, and assignment operators in C++ programs.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:8.9,y:4.25,w:3.7,h:2.1,valign:"top",fontFace:BODY});
  s.addNotes("Read aloud. Note this week hits the 'math operations and logical reasoning' part of CLO 1 head-on. Reassure: the math is simple (+ - * /), and we'll take the logic operators slowly with everyday examples.");
}

/* ---------------- 4 — IPO FIT ---------------- */
{
  const s = slide();
  header(s, "Today Completes the I-P-O Loop");
  s.addText("Finally, all three steps in one program:",{x:0.6,y:1.7,w:12,h:0.5,fontFace:BODY,fontSize:17,color:INK});
  const steps=[["Input","cin >> reads what the user types","cin"],["Process","operators do the work","+  -  *  /  %"],["Output","cout << shows the result","cout"]];
  steps.forEach((r,i)=>{
    const cx=0.6+i*4.15;
    card(s,cx,2.4,3.85,2.9,i===1?CARD:WHITE);
    badge(s,cx+1.5,2.7,0.8,[TEAL,SEA,AMBER][i],r[0][0],i===2?DARK:WHITE);
    s.addText(r[0],{x:cx+0.2,y:3.65,w:3.45,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:INK,align:"center"});
    s.addText(r[1],{x:cx+0.3,y:4.18,w:3.25,h:0.6,fontFace:BODY,fontSize:13.5,color:INK,align:"center",valign:"top"});
    s.addText(r[2],{x:cx+0.3,y:4.82,w:3.25,h:0.4,fontFace:MONO,fontSize:14,bold:true,color:TEAL,align:"center"});
    if(i<2) s.addText("→",{x:cx+3.75,y:2.4,w:0.6,h:2.9,fontFace:BODY,fontSize:32,bold:true,color:AMBER,align:"center",valign:"middle"});
  });
  s.addText("Every useful program is some version of this loop.",{x:0.6,y:5.7,w:12.15,h:0.5,fontFace:BODY,fontSize:16,italic:true,color:MUTE,align:"center"});
  s.addNotes("This is the payoff of two weeks of IPO framing. Until now our programs had no real Input. cin fills that gap. Keep pointing back to this loop — the diagnostics show identifying I-P-O is this cohort's weak spot, so repetition is the medicine.");
}

/* ---------------- 5 — DIVIDER: I/O ---------------- */
divider("Output & Input", "01", "Showing results with cout, reading data with cin").addNotes(
  "We already know cout. Ask: 'How can a program get information from the person using it, while it runs?' That's cin.");

/* ---------------- 6 — OUTPUT REVIEW ---------------- */
{
  const s = slide();
  header(s, "Output — cout (Quick Review)");
  s.addText("cout sends things OUT to the screen. Chain several with << .",
    {x:0.6,y:1.7,w:12,h:0.5,fontFace:BODY,fontSize:17,color:INK});
  code(s,0.6,2.4,7.7,2.0,[
    {text:"cout << \"Hello\";",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << \"Age: \" << 18;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << name << \" is \" << age;",options:{color:"F4C77B",breakLine:false}},
  ]);
  card(s,8.5,2.4,4.25,2.0,CARD);
  s.addText("Remember the arrow",{x:8.8,y:2.6,w:3.7,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText("<<  points AWAY from cout — the data flows OUT to the screen.",
    {x:8.8,y:3.05,w:3.7,h:1.2,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  s.addNotes("Fast review — they've used cout since Week 1. Reinforce the << arrow direction: data going OUT. Set up the contrast for cin next, which uses the opposite arrow >>.");
}

/* ---------------- 7 — NEW LINES ---------------- */
{
  const s = slide();
  header(s, "Moving to a New Line");
  card(s,0.6,1.9,6.0,3.0,WHITE);
  s.addText("Use endl or \\n to jump to the next line.",{x:0.95,y:2.1,w:5.3,h:0.6,fontFace:BODY,fontSize:17,bold:true,color:INK});
  code(s,0.95,2.8,5.1,1.8,[
    {text:"cout << \"Name: Juan\" << endl;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << \"Age: 18\\n\";",options:{color:"F4C77B",breakLine:false}},
  ]);
  card(s,6.95,1.9,5.8,3.0,DARK);
  s.addText("Output",{x:7.3,y:2.1,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:SEA});
  s.addShape("rect",{x:7.3,y:2.6,w:5.1,h:1.9,fill:{color:"000000"}});
  s.addText("Name: Juan\nAge: 18",{x:7.5,y:2.75,w:4.8,h:1.6,fontFace:MONO,fontSize:15,color:"5AE68A",valign:"top"});
  s.addText("endl and \\n do the same job — both start a new line. Without them, everything prints on one line.",
    {x:0.6,y:5.2,w:12,h:0.6,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("Beginners often wonder why their output is all crammed together — this is why. Show it live: run without endl, then with. \\n is a shortcut inside quotes; endl is separate. Either is fine.");
}

/* ---------------- 8 — INPUT cin ---------------- */
{
  const s = slide();
  header(s, "Input — cin Reads From the User");
  card(s,0.6,1.9,6.0,4.3,WHITE);
  s.addText("cin >> takes what the user types and puts it INTO a variable.",
    {x:0.95,y:2.15,w:5.3,h:1.2,fontFace:BODY,fontSize:18,color:INK,valign:"top"});
  code(s,0.95,3.3,5.1,1.6,[
    {text:"int age;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << \"Enter age: \";",options:{color:"E8F4F6",breakLine:true}},
    {text:"cin >> age;",options:{color:"F4C77B",breakLine:false}},
  ]);
  s.addText("Always tell the user what to type first (a prompt with cout).",
    {x:0.95,y:5.05,w:5.1,h:0.9,fontFace:BODY,fontSize:13,italic:true,color:MUTE,valign:"top"});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("Watch the arrow!",{x:7.3,y:2.15,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText([
    {text:"cout << ",options:{fontFace:MONO,fontSize:15,bold:true,color:TEAL}},
    {text:" data OUT to screen\n\n",options:{fontFace:BODY,fontSize:15,color:INK,breakLine:true}},
    {text:"cin >> ",options:{fontFace:MONO,fontSize:15,bold:true,color:AMBER}},
    {text:" data IN from keyboard",options:{fontFace:BODY,fontSize:15,color:INK}},
  ],{x:7.3,y:2.75,w:5.1,h:1.8,fontFace:BODY,valign:"top"});
  s.addText("The arrows point in the direction the data travels.",
    {x:7.3,y:5.0,w:5.1,h:0.9,fontFace:BODY,fontSize:13,italic:true,color:MUTE,valign:"top"});
  s.addNotes("The KEY idea: cout uses << (out), cin uses >> (in). The arrows literally point the way the data moves — out to the screen, or in from the keyboard. Always pair cin with a cout prompt so the user knows what to type. Demo it live so they see the program pause and wait for typing.");
}

/* ---------------- 9 — cin + cout PROGRAM ---------------- */
{
  const s = slide();
  header(s, "A Program That Talks Back");
  code(s,0.6,1.8,7.7,4.4,[
    {text:"#include <iostream>",options:{color:"7FD4E0",breakLine:true}},
    {text:"using namespace std;",options:{color:"7FD4E0",breakLine:true}},
    {text:"int main() {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    int age;",options:{color:"F4C77B",breakLine:true}},
    {text:"    cout << \"Enter your age: \";",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cin >> age;",options:{color:"F4C77B",breakLine:true}},
    {text:"    cout << \"Next year you are \"",options:{color:"E8F4F6",breakLine:true}},
    {text:"         << age + 1;",options:{color:"E8F4F6",breakLine:true}},
    {text:"    return 0;",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.5,1.8,4.25,2.4,DARK);
  s.addText("Sample run",{x:8.8,y:2.0,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:SEA});
  s.addShape("rect",{x:8.8,y:2.5,w:3.65,h:1.5,fill:{color:"000000"}});
  s.addText("Enter your age: 18\nNext year you are 19",{x:9.0,y:2.62,w:3.4,h:1.3,fontFace:MONO,fontSize:13,color:"5AE68A",valign:"top"});
  card(s,8.5,4.35,4.25,1.85,CARD);
  s.addText("This is I-P-O!",{x:8.8,y:4.5,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:AMBER});
  s.addText(bullets(["Input: cin >> age","Process: age + 1","Output: cout <<"],{fontSize:13}),{x:8.8,y:4.9,w:3.65,h:1.3,valign:"top"});
  s.addNotes("Live-code and run this. Point out the exact I-P-O parts on the right. Emphasize age + 1 happens in the Process step. Let students run it and type different ages so the program feels alive and responsive.");
}

/* ---------------- 10 — DIVIDER: ARITHMETIC ---------------- */
divider("Arithmetic Operators", "02", "Making the program do the math").addNotes(
  "Ask: 'What symbols do we use for plus, minus, times, and divide on a computer?' Collect guesses — * and / surprise some students.");

/* ---------------- 11 — ARITHMETIC TABLE ---------------- */
{
  const s = slide();
  header(s, "The 5 Arithmetic Operators");
  table(s,
    [{label:"OP",w:1.6},{label:"MEANING",w:4.6},{label:"EXAMPLE",w:3.5},{label:"RESULT",w:2.4}],
    [
      [{t:"+",mono:true,bold:true,color:TEAL,sz:16},{t:"Addition",},{t:"5 + 2",mono:true},{t:"7",mono:true,bold:true}],
      [{t:"-",mono:true,bold:true,color:TEAL,sz:16},{t:"Subtraction",},{t:"5 - 2",mono:true},{t:"3",mono:true,bold:true}],
      [{t:"*",mono:true,bold:true,color:TEAL,sz:16},{t:"Multiplication",},{t:"5 * 2",mono:true},{t:"10",mono:true,bold:true}],
      [{t:"/",mono:true,bold:true,color:TEAL,sz:16},{t:"Division",},{t:"6 / 2",mono:true},{t:"3",mono:true,bold:true}],
      [{t:"%",mono:true,bold:true,color:TEAL,sz:16},{t:"Modulo (remainder)",},{t:"7 % 2",mono:true},{t:"1",mono:true,bold:true}],
    ],
    0.6, 1.8, 12.15, 0.82);
  s.addText("We use * for times and / for divide — not × or ÷.",{x:0.6,y:6.55,w:12,h:0.4,fontFace:BODY,fontSize:14,italic:true,color:TEAL,align:"center"});
  s.addNotes("Note * and / instead of the math symbols × and ÷ — a common surprise. Modulo (%) gives the REMAINDER, not the quotient; it gets its own slide next. Ask the class to compute a couple more examples aloud to warm up the math (this cohort tested ~42% in math, so build confidence gently).");
}

/* ---------------- 12 — INTEGER DIVISION ---------------- */
{
  const s = slide();
  header(s, "Careful: Integer Division");
  card(s,0.6,1.9,6.0,4.3,REDBG);
  s.addText("Whole number ÷ whole number = whole number",{x:0.95,y:2.15,w:5.3,h:0.7,fontFace:BODY,fontSize:16,bold:true,color:REDINK});
  code(s,0.95,2.9,5.1,1.1,[
    {text:"int x = 5 / 2;  ",options:{color:"F4C77B"}},{text:"// 2, not 2.5!",options:{color:"F6A5A0",breakLine:false}},
  ]);
  s.addText("C++ throws away the decimal part when both numbers are whole (int).",
    {x:0.95,y:4.2,w:5.1,h:1.2,fontFace:BODY,fontSize:14,color:REDINK,valign:"top"});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("The fix: use a decimal",{x:7.3,y:2.15,w:5,h:0.6,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  code(s,7.3,2.9,5.1,1.1,[
    {text:"double x = 5.0 / 2; ",options:{color:"F4C77B"}},{text:"// 2.5",options:{color:"9FE0B0",breakLine:false}},
  ]);
  s.addText("If you want decimals in the answer, at least one number must be a decimal, and store it in a double.",
    {x:7.3,y:4.2,w:5.1,h:1.4,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  s.addNotes("This surprises everyone. 5/2 giving 2 (not 2.5) is not a bug — with two whole numbers, C++ does whole-number division and drops the remainder. To keep decimals, make one value a decimal (5.0) and store in double. Demo both live; the difference lands better when they see it.");
}

/* ---------------- 13 — MODULO ---------------- */
{
  const s = slide();
  header(s, "Modulo (%) — the Remainder");
  card(s,0.6,1.9,6.0,4.3,WHITE);
  s.addText("% gives what's LEFT OVER after dividing.",{x:0.95,y:2.15,w:5.3,h:0.6,fontFace:BODY,fontSize:17,bold:true,color:INK});
  code(s,0.95,2.85,5.1,1.6,[
    {text:"7 % 2  ",options:{color:"F4C77B"}},{text:"// 1 (7 = 3·2 + 1)",options:{color:"6F9BB0",breakLine:true}},
    {text:"10 % 5 ",options:{color:"F4C77B"}},{text:"// 0 (divides evenly)",options:{color:"6F9BB0",breakLine:false}},
  ]);
  s.addText("A number is EVEN when  n % 2 == 0.",{x:0.95,y:4.6,w:5.1,h:0.6,fontFace:BODY,fontSize:14,italic:true,color:TEAL});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("Analogy: sharing candies",{x:7.3,y:2.15,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText("You have 7 candies to split between 2 kids. Each gets 3 (that's 7 / 2), and 1 candy is left over — that leftover is 7 % 2.",
    {x:7.3,y:2.75,w:5.1,h:2.0,fontFace:BODY,fontSize:15,color:MUTE,valign:"top"});
  s.addNotes("Modulo confuses beginners, so lead with the candies analogy: division tells you how many EACH gets; modulo tells you what's LEFT OVER. The even/odd check (n % 2 == 0) is the most common real use — flag it now, we'll use it in later weeks with conditionals and loops.");
}

/* ---------------- 14 — ORDER OF OPERATIONS ---------------- */
{
  const s = slide();
  header(s, "Order of Operations");
  s.addText("Like in math: * and / happen before + and - . Use ( ) to control the order.",
    {x:0.6,y:1.7,w:12,h:0.5,fontFace:BODY,fontSize:17,color:INK});
  const rows=[["2 + 3 * 4","14","* is done first: 2 + 12"],["(2 + 3) * 4","20","( ) forces + first: 5 * 4"]];
  rows.forEach((r,i)=>{
    const cy=2.5+i*1.3;
    card(s,0.6,cy,12.15,1.1,i%2?WHITE:CARD);
    s.addText(r[0],{x:1.0,y:cy,w:4.0,h:1.1,fontFace:MONO,fontSize:18,bold:true,color:TEAL,valign:"middle"});
    s.addText("=",{x:5.0,y:cy,w:0.5,h:1.1,fontFace:BODY,fontSize:18,bold:true,color:MUTE,align:"center",valign:"middle"});
    s.addText(r[1],{x:5.5,y:cy,w:1.5,h:1.1,fontFace:MONO,fontSize:20,bold:true,color:AMBER,valign:"middle"});
    s.addText(r[2],{x:7.2,y:cy,w:5.4,h:1.1,fontFace:BODY,fontSize:15,color:INK,valign:"middle"});
  });
  s.addText("When in doubt, add parentheses — they make your intent clear and safe.",
    {x:0.6,y:5.4,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL,align:"center"});
  s.addNotes("Tie to the PEMDAS/MDAS they learned in school — same idea. The safe habit for beginners: use parentheses generously to make the order obvious. Don't drill precedence tables; just teach 'multiply/divide before add/subtract, and ( ) wins.'");
}

/* ---------------- 15 — DIVIDER: ASSIGNMENT ---------------- */
divider("Assignment Operators", "03", "Putting values into variables — with shortcuts").addNotes(
  "Recall from last week: = means 'put into', not 'equals'. Today: handy shortcuts for updating a variable.");

/* ---------------- 16 — ASSIGNMENT ---------------- */
{
  const s = slide();
  header(s, "Assignment & Shortcuts");
  table(s,
    [{label:"OPERATOR",w:2.6},{label:"MEANING",w:5.0},{label:"SAME AS",w:4.5}],
    [
      [{t:"=",mono:true,bold:true,color:TEAL,sz:16},{t:"Put the value in the box",},{t:"x = 5;",mono:true}],
      [{t:"+=",mono:true,bold:true,color:TEAL,sz:16},{t:"Add, then store back",},{t:"x = x + 3;",mono:true}],
      [{t:"-=",mono:true,bold:true,color:TEAL,sz:16},{t:"Subtract, then store back",},{t:"x = x - 2;",mono:true}],
      [{t:"*=",mono:true,bold:true,color:TEAL,sz:16},{t:"Multiply, then store back",},{t:"x = x * 4;",mono:true}],
      [{t:"/=",mono:true,bold:true,color:TEAL,sz:16},{t:"Divide, then store back",},{t:"x = x / 2;",mono:true}],
    ],
    0.6, 1.8, 12.15, 0.82);
  s.addText("score += 10;  reads as: take score, add 10, put the result back in score.",
    {x:0.6,y:6.55,w:12,h:0.4,fontFace:BODY,fontSize:14,italic:true,color:TEAL,align:"center"});
  s.addNotes("These are just shortcuts — every one can be written the long way (right column). += is the most common; connect it to last week's score = score + 5 from the scoreboard. Reassure: you never HAVE to use the shortcuts, but you'll see them everywhere.");
}

/* ---------------- 17 — DIVIDER: RELATIONAL & LOGICAL ---------------- */
divider("Relational & Logical", "04", "Comparing values and combining conditions").addNotes(
  "This is the logic-heavy part — the cohort's weakest area. Slow down. These operators answer YES/NO (true/false) questions, which sets up next lessons on decisions.");

/* ---------------- 18 — RELATIONAL ---------------- */
{
  const s = slide();
  header(s, "Relational Operators — Compare Values");
  s.addText("They ask a yes/no question. The answer is true or false (a bool).",
    {x:0.6,y:1.62,w:12,h:0.45,fontFace:BODY,fontSize:16,color:INK});
  table(s,
    [{label:"OP",w:1.5},{label:"MEANING",w:4.6},{label:"EXAMPLE",w:3.5},{label:"ANSWER",w:2.5}],
    [
      [{t:"==",mono:true,bold:true,color:TEAL,sz:15},{t:"equal to"},{t:"5 == 5",mono:true},{t:"true",mono:true,bold:true,color:"1E7B4F"}],
      [{t:"!=",mono:true,bold:true,color:TEAL,sz:15},{t:"not equal to"},{t:"5 != 3",mono:true},{t:"true",mono:true,bold:true,color:"1E7B4F"}],
      [{t:">",mono:true,bold:true,color:TEAL,sz:15},{t:"greater than"},{t:"3 > 5",mono:true},{t:"false",mono:true,bold:true,color:RED}],
      [{t:"<",mono:true,bold:true,color:TEAL,sz:15},{t:"less than"},{t:"3 < 5",mono:true},{t:"true",mono:true,bold:true,color:"1E7B4F"}],
      [{t:">=",mono:true,bold:true,color:TEAL,sz:15},{t:"greater than or equal"},{t:"5 >= 5",mono:true},{t:"true",mono:true,bold:true,color:"1E7B4F"}],
      [{t:"<=",mono:true,bold:true,color:TEAL,sz:15},{t:"less than or equal"},{t:"6 <= 5",mono:true},{t:"false",mono:true,bold:true,color:RED}],
    ],
    0.6, 2.15, 12.15, 0.72);
  s.addNotes("Connect the answer back to Week 2's bool type — comparisons produce true/false. Read each aloud as a question: 'is 3 greater than 5? false.' Have the class answer a few before revealing. Keep it verbal and slow; this is where the logic scaffolding matters most.");
}

/* ---------------- 19 — = vs == ---------------- */
{
  const s = slide();
  header(s, "The Big Trap:  =  vs  ==");
  card(s,0.6,1.95,6.0,4.2,CARD);
  s.addText("=  (one) means ASSIGN",{x:0.95,y:2.2,w:5.3,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:TEAL});
  code(s,0.95,2.8,5.1,1.0,[{text:"age = 18;  ",options:{color:"F4C77B"}},{text:"// put 18 in age",options:{color:"6F9BB0"}}]);
  s.addText("Puts a value INTO the box.",{x:0.95,y:4.0,w:5.1,h:0.5,fontFace:BODY,fontSize:14,color:MUTE});
  card(s,6.95,1.95,5.8,4.2,WHITE);
  s.addText("==  (two) means COMPARE",{x:7.3,y:2.2,w:5.3,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:AMBER});
  code(s,7.3,2.8,5.1,1.0,[{text:"age == 18 ",options:{color:"F4C77B"}},{text:"// is age 18?",options:{color:"6F9BB0"}}]);
  s.addText("Asks a question → true or false.",{x:7.3,y:4.0,w:5.1,h:0.5,fontFace:BODY,fontSize:14,color:MUTE});
  s.addText("Mixing these up is the #1 beginner bug. One =  puts in;  two ==  asks 'equal?'",
    {x:0.6,y:5.5,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,bold:true,color:RED,align:"center"});
  s.addNotes("Spend real time here — this is the single most common logic bug for beginners. Chant it: 'one equals puts in, two equals asks.' Write age = 18 vs age == 18 on the board and have the class say which assigns and which compares. Worth over-teaching.");
}

/* ---------------- 20 — LOGICAL ---------------- */
{
  const s = slide();
  header(s, "Logical Operators — Combine Conditions");
  const ops=[
    ["&&","AND","BOTH must be true","age >= 18 && enrolled",TEAL],
    ["||","OR","AT LEAST ONE is true","isVIP || hasTicket",SEA],
    ["!","NOT","flips true / false","!raining",AMBER],
  ];
  ops.forEach((o,i)=>{
    const cx=0.6+i*4.15;
    card(s,cx,1.95,3.85,4.1,WHITE);
    s.addShape("roundRect",{x:cx+0.3,y:2.25,w:3.25,h:0.75,rectRadius:0.06,fill:{color:o[4]}});
    s.addText(o[0],{x:cx+0.3,y:2.25,w:3.25,h:0.75,align:"center",valign:"middle",fontFace:MONO,fontSize:20,bold:true,color:i===2?DARK:WHITE});
    s.addText(o[1],{x:cx+0.3,y:3.15,w:3.25,h:0.5,align:"center",fontFace:BODY,fontSize:18,bold:true,color:INK});
    s.addText(o[2],{x:cx+0.35,y:3.7,w:3.15,h:0.7,align:"center",fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
    code(s,cx+0.35,4.45,3.15,1.2,[{text:o[3],options:{color:"F4C77B"}}]);
  });
  s.addNotes("Use everyday sentences: '&&' = you may enter if you are 18 AND enrolled (both needed). '||' = free entry if VIP OR you have a ticket (either works). '!' = go out if it is NOT raining. Keep it in plain language before code; the diagnostics show logical reasoning is weakest, so anchor on real situations.");
}

/* ---------------- 21 — COMBINING ---------------- */
{
  const s = slide();
  header(s, "Putting Conditions Together");
  s.addText("Real questions often combine a comparison and a logical operator:",
    {x:0.6,y:1.7,w:12,h:0.5,fontFace:BODY,fontSize:17,color:INK});
  const rows=[
    ["age >= 18 && grade >= 75","Old enough AND passing"],
    ["day == \"Sat\" || day == \"Sun\"","It's Saturday OR Sunday"],
    ["!(score < 50)","NOT failing (i.e. 50 or above)"],
  ];
  rows.forEach((r,i)=>{
    const cy=2.5+i*1.2;
    card(s,0.6,cy,6.6,1.0,CODEBG);
    s.addText(r[0],{x:0.9,y:cy,w:6.1,h:1.0,fontFace:MONO,fontSize:15,color:"F4C77B",valign:"middle"});
    s.addText("→",{x:7.3,y:cy,w:0.5,h:1.0,fontFace:BODY,fontSize:22,bold:true,color:AMBER,align:"center",valign:"middle"});
    s.addText(r[1],{x:7.9,y:cy,w:4.8,h:1.0,fontFace:BODY,fontSize:15,color:INK,valign:"middle"});
  });
  s.addText("These true/false results are what powers decisions — our next big topic.",
    {x:0.6,y:6.3,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL,align:"center"});
  s.addNotes("Read each combined condition in plain English first, then show the code. This directly previews Conditional Statements (Week 6) — these true/false expressions become the questions an if-statement asks. Keep the examples relatable (age, grades, days).");
}

/* ---------------- 22 — MINI PROGRAM ---------------- */
{
  const s = slide();
  header(s, "Your Turn — Simple Calculator");
  card(s,0.6,1.85,6.05,4.5,WHITE);
  s.addText("Task",{x:0.95,y:2.1,w:5,h:0.45,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  s.addText(bullets([
    "Ask the user for two numbers (cin).",
    "Show their sum, difference, and product.",
    "Show the remainder using % .",
    "Add a label to each result (cout).",
  ],{fontSize:14.5}),{x:0.95,y:2.55,w:5.4,h:3.2,valign:"top"});
  card(s,6.85,1.85,5.9,4.5,CARD);
  s.addText("Starter",{x:7.2,y:2.05,w:5,h:0.45,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  code(s,7.2,2.55,5.25,3.5,[
    {text:"int a, b;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << \"First: \";",options:{color:"E8F4F6",breakLine:true}},
    {text:"cin >> a;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << \"Second: \";",options:{color:"E8F4F6",breakLine:true}},
    {text:"cin >> b;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << \"Sum: \" << a + b;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  s.addNotes("All hands-on in class; pair students without a PC. Circulate for the usual issues: << vs >>, missing semicolons, and integer division if they try averages. Fast finishers can add a comparison (is a > b?) using relational operators. Have volunteers show output.");
}

/* ---------------- 23 — COMMON MISTAKES ---------------- */
{
  const s = slide();
  header(s, "Common Mistakes to Avoid");
  const rows=[["Used = instead of ==","== compares; = assigns"],["cin << age  (wrong arrow)","cin >> age  (data comes IN)"],["Expected 2.5 from 5 / 2","Use 5.0 / 2 and a double"],["No prompt before cin","Add a cout so the user knows what to type"]];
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
  s.addNotes("These four cover most Week-3 errors. The = vs == and the arrow direction are the big two. When a student is stuck, calmly match their code to a row here and let them self-correct — that self-diagnosis skill is what we keep building.");
}

/* ---------------- 24 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Recap — What We Learned Today");
  const items=[
    ["cout / cin","<< sends out · >> reads in"],
    ["Arithmetic","+  -  *  /  %"],
    ["Integer division","5 / 2 = 2 (use 5.0 for 2.5)"],
    ["Assignment","= , += , -= , *= , /="],
    ["Relational","==  !=  >  <  >=  <=  → true/false"],
    ["Logical","&& (and) · || (or) · ! (not)"],
  ];
  const cols=2, cw=5.9, ch=1.3, x0=0.6, y0=1.75, gx=0.35, gy=0.28;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.28,cy+0.35,0.6,SEA,"✓");
    s.addText(it[0],{x:cx+1.05,y:cy+0.15,w:cw-1.2,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:INK});
    s.addText(it[1],{x:cx+1.05,y:cy+0.66,w:cw-1.2,h:0.55,fontFace:BODY,fontSize:12.5,color:MUTE});
  });
  s.addNotes("Recap by asking, not telling. Highlight the two traps one more time: = vs == , and integer division. Praise them — they can now build a real interactive program that takes input, computes, and responds.");
}

/* ---------------- 25 — CHECKPOINT + REVIEW ---------------- */
{
  const s = slide();
  header(s, "Review & Think Deeper");
  card(s,0.6,1.6,12.15,1.15,CARD);
  badge(s,0.9,1.85,0.65,AMBER,"?",DARK);
  s.addText([
    {text:"Checkpoint:  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"What is the difference between  =  and  ==  ?",options:{color:INK,fontSize:16}},
  ],{x:1.75,y:1.6,w:10.7,h:1.15,fontFace:BODY,valign:"middle"});
  s.addText("Think deeper — discuss with a seatmate:",{x:0.7,y:2.95,w:11,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:MUTE});
  const qs=[
    "Why does 5 / 2 give 2 in C++? How would you get 2.5 instead?",
    "In the arrows cout << and cin >> , why do they point in opposite directions?",
    "Give a real example where you'd use % (the remainder).",
    "Write a condition (in words or code) for: 'age is at least 18 AND grade is passing.'",
    "When would you use || (OR) instead of && (AND)?",
  ];
  card(s,0.6,3.4,12.15,3.15,WHITE);
  s.addText(qs.map((q,i)=>({text:q,options:{bullet:{indent:20},breakLine:i!==qs.length-1,paraSpaceAfter:10,fontFace:BODY,fontSize:15,color:INK}})),
    {x:1.0,y:3.65,w:11.4,h:2.7,valign:"top"});
  s.addNotes("Checkpoint first (quick recall: = assigns, == compares). The five questions are think/pair/share. Q4 and Q5 build the logical-reasoning muscle the diagnostics flagged; accept plain-English answers. Q3 (even/odd, grouping) shows modulo's real value. Reward reasoning over perfect syntax.");
}

/* ---------------- 26 — NEXT WEEK PRIMER ---------------- */
{
  const s = slide(true);
  s.addText("See You Next Week!",{x:0.8,y:1.4,w:11.7,h:0.9,fontFace:HEAD,fontSize:40,bold:true,color:WHITE});
  s.addText("Week 4 — Strings",{x:0.82,y:2.5,w:11.7,h:0.6,fontFace:BODY,fontSize:22,color:SEA});
  s.addText("We'll work with text: names, words, and sentences — and do useful things with them.",
    {x:0.82,y:3.2,w:11.5,h:0.6,fontFace:BODY,fontSize:16,italic:true,color:"CFE9EC"});
  card(s,0.8,4.2,11.7,2.1,"0C384A");
  s.addText("Think about this before next week:",{x:1.1,y:4.4,w:11,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"When you sign up for an app, it asks for your first name and last name, then greets you: \"Welcome, Juan Dela Cruz!\"\n",options:{fontSize:15,color:"E8F4F6",breakLine:true,paraSpaceAfter:8}},
    {text:"How might a program join two separate words into one full name? We'll find out with strings.",options:{fontSize:15,italic:true,color:"9FD9DD"}},
  ],{x:1.1,y:4.85,w:11.2,h:1.3,fontFace:BODY,valign:"top"});
  s.addNotes("End on curiosity, no home coding. The sign-up scenario previews strings: joining first + last name (concatenation), reading full text with getline, and simple string operations. It also reuses this week's cin (Input) so the thread stays connected. Leave them feeling capable.");
}

p.writeFile({ fileName: "/sessions/magical-cool-shannon/mnt/outputs/Week03_Input_Output_and_Operators.pptx" }).then(f=>console.log("WROTE", f, "slides:", n));
