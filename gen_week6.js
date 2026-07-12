const pptxgen = require("pptxgenjs");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "ITC 12";
p.title = "Computer Programming 1 - Week 6";

const DARK = "04293A", TEAL = "046E8F", SEA = "0F9D9D", AMBER = "F4A81D";
const INK = "1F3540", MUTE = "6A7C84", WHITE = "FFFFFF";
const CARD = "F2F8F9", LINEC = "D8E6EA", CODEBG = "062A3A", RED = "C0392B", REDBG = "FBEEEC", REDINK = "92392B", GREEN = "1E7B4F";
const HEAD = "Cambria", BODY = "Calibri", MONO = "Courier New";
const WK = "W6";

let n = 0;
function slide(dark) {
  n++;
  const s = p.addSlide();
  s.background = { color: dark ? DARK : WHITE };
  if (!dark) {
    s.addText("ITC 12 · Computer Programming 1 · Week 6", { x:0.5, y:7.08, w:8, h:0.3, fontFace:BODY, fontSize:9, color:MUTE });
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
  s.addText("Conditional Statements", { x:0.8, y:2.05, w:11.7, h:1.3, fontFace:HEAD, fontSize:46, bold:true, color:WHITE });
  s.addText("Week 6 — Teaching the program to make decisions",
    { x:0.82, y:3.45, w:11.7, h:0.6, fontFace:BODY, fontSize:18, italic:true, color:"CFE9EC" });
  badge(s, 0.85, 4.65, 0.55, AMBER, "6", DARK);
  s.addText("\"IF this is true, THEN do that.\" — the heart of a smart program.",
    { x:1.55, y:4.65, w:10.8, h:0.55, fontFace:BODY, fontSize:15, color:"9FD9DD", valign:"middle" });
  s.addText("Southland College · School of Engineering, Computer Studies and Architecture",
    { x:0.82, y:6.6, w:11.7, h:0.4, fontFace:BODY, fontSize:12, color:"7FB6BC" });
  s.addNotes("INSTRUCTOR NOTE (cohort): This is the most logic-heavy topic so far, and logical reasoning is this group's weakest diagnostic area. Go slow, use everyday decisions, and trace every example by hand. Welcome them back after the Preliminary Exam. Build directly on Week 3's relational/logical operators — those true/false results are the 'condition' an if-statement checks.");
}

/* ---------------- 2 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Welcome Back — Quick Recap");
  s.addText("Today's topic is built on the operators from Week 3. Let's refresh the building blocks:",
    {x:0.6,y:1.55,w:12,h:0.4,fontFace:BODY,fontSize:15,color:INK});
  const items=[
    ["Relational","== != > < >= <=  → give true/false"],
    ["Logical","&& (and) · || (or) · ! (not)"],
    ["A condition","a question that is true or false"],
    ["bool","the true/false value itself"],
  ];
  const cols=2, cw=5.9, ch=1.3, x0=0.6, y0=2.05, gx=0.35, gy=0.28;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.3,cy+0.35,0.6,SEA,"✓");
    s.addText(it[0],{x:cx+1.05,y:cy+0.15,w:cw-1.2,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:INK});
    s.addText(it[1],{x:cx+1.05,y:cy+0.66,w:cw-1.2,h:0.55,fontFace:BODY,fontSize:12.5,color:MUTE});
  });
  card(s,0.6,5.0,12.15,1.35,CARD);
  badge(s,0.95,5.28,0.7,AMBER,"?",DARK);
  s.addText([
    {text:"Warm-up:  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"Is  (age >= 18)  true or false when age is 20? When age is 15? Today we make the program ACT on that answer.",options:{color:INK,fontSize:16}},
  ],{x:1.85,y:5.0,w:10.6,h:1.35,fontFace:BODY,valign:"middle"});
  s.addNotes("Refresh the operators quickly — conditionals are useless without them. The warm-up gets students producing true/false answers, then previews the leap: instead of just knowing the answer, the program will DO something different depending on it.");
}

/* ---------------- 3 — OBJECTIVES ---------------- */
{
  const s = slide();
  header(s, "Today's Learning Objectives");
  card(s,0.6,1.7,7.7,4.9,WHITE);
  s.addText("By the end of this meeting, you will be able to:", {x:0.95,y:1.95,w:7,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  const objs=[
    "Explain how a program makes decisions using conditions.",
    "Write an if statement and an if-else statement.",
    "Use an if-else if-else chain to handle several cases.",
    "Combine conditions with && , || , and ! .",
    "Trace a conditional program to predict its output.",
  ];
  s.addText(bullets(objs,{fontSize:15,color:INK,paraSpaceAfter:11}), {x:0.95,y:2.5,w:7,h:3.9,valign:"top"});
  card(s,8.6,1.7,4.2,4.9,CARD);
  s.addText("Curriculum Alignment",{x:8.9,y:1.95,w:3.6,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  badge(s,8.9,2.55,0.7,AMBER,"CLO 1",DARK);
  s.addText([
    {text:"CLO 1\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain fundamental computing concepts and the logical reasoning used in basic C++ programs, including control structures.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:9.75,y:2.5,w:2.85,h:1.6,valign:"top",fontFace:BODY});
  s.addText([
    {text:"Week 6 ILO\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain the use of conditional statements in implementing decision-making in C++ programs.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:8.9,y:4.35,w:3.7,h:2.0,valign:"top",fontFace:BODY});
  s.addNotes("Read aloud. Point to 'logical reasoning' in CLO 1 — this week hits it directly. Objective 5 (tracing) is the skill that proves understanding; we'll practice it several times today.");
}

/* ---------------- 4 — DECISIONS EVERYWHERE ---------------- */
{
  const s = slide();
  header(s, "Programs Make Decisions");
  card(s,0.6,1.8,6.0,4.5,WHITE);
  s.addText("Until now, our programs ran every line, top to bottom, no matter what.",
    {x:0.95,y:2.1,w:5.3,h:1.1,fontFace:BODY,fontSize:18,color:INK,valign:"top"});
  s.addText("Real programs need to CHOOSE — to do different things in different situations.",
    {x:0.95,y:3.3,w:5.3,h:1.3,fontFace:BODY,fontSize:16,color:MUTE,valign:"top"});
  s.addText("That's what conditional statements are for.",
    {x:0.95,y:4.9,w:5.3,h:0.9,fontFace:BODY,fontSize:16,italic:true,bold:true,color:TEAL,valign:"top"});
  card(s,6.95,1.8,5.8,4.5,CARD);
  s.addText("You do this all day",{x:7.3,y:2.05,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText(bullets([
    "IF it's raining, THEN bring an umbrella.",
    "IF I have load, THEN I'll message back.",
    "IF the grade is 75+, THEN I passed.",
    "IF the light is red, THEN stop.",
  ],{fontSize:15,color:INK}),{x:7.3,y:2.65,w:5.1,h:3.4,valign:"top"});
  s.addNotes("Anchor decisions in daily life FIRST, before any code — this cohort reasons better from concrete situations. Every 'IF...THEN' sentence they say is exactly what an if-statement does. Collect a few of their own IF-THEN examples out loud.");
}

/* ---------------- 5 — DIVIDER: THE IF ---------------- */
divider("The if Statement", "01", "Do something only when a condition is true").addNotes(
  "Move from everyday IF-THEN into C++ syntax. Keep the sentence 'IF condition THEN do this' on their minds.");

/* ---------------- 6 — IF SYNTAX ---------------- */
{
  const s = slide();
  header(s, "Writing an if Statement");
  code(s,0.6,1.85,7.0,2.4,[
    {text:"if (condition) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    // runs ONLY if the",options:{color:"6F9BB0",breakLine:true}},
    {text:"    // condition is true",options:{color:"6F9BB0",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,7.75,1.85,5.0,2.4,CARD);
  s.addText("The parts",{x:8.05,y:2.05,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"if",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:14}},
    {text:"  — the keyword\n",options:{fontSize:13.5,color:MUTE,breakLine:true}},
    {text:"( )",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:14}},
    {text:"  — the true/false condition\n",options:{fontSize:13.5,color:MUTE,breakLine:true}},
    {text:"{ }",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:14}},
    {text:"  — the block to run",options:{fontSize:13.5,color:MUTE}},
  ],{x:8.05,y:2.5,w:4.5,h:1.7,fontFace:BODY,valign:"top"});
  s.addText("Read it as:  \"IF this condition is true, THEN run the code inside the braces.\"",
    {x:0.6,y:4.6,w:12,h:0.5,fontFace:BODY,fontSize:16,italic:true,color:TEAL});
  s.addText("If the condition is false, the program simply skips the whole block.",
    {x:0.6,y:5.3,w:12,h:0.5,fontFace:BODY,fontSize:15,color:MUTE});
  s.addNotes("Break the syntax into named parts and keep tying each back to the English sentence. Stress: no semicolon right after the ( ) — that's a classic bug we'll revisit. The braces { } hold what runs when true.");
}

/* ---------------- 7 — HOW IF WORKS (FLOW) ---------------- */
{
  const s = slide();
  header(s, "How the if Decides");
  // condition box
  s.addShape("roundRect",{x:0.9,y:2.7,w:3.4,h:1.5,rectRadius:0.1,fill:{color:TEAL}});
  s.addText("Is the condition\ntrue?",{x:0.9,y:2.7,w:3.4,h:1.5,align:"center",valign:"middle",fontFace:BODY,fontSize:17,bold:true,color:WHITE});
  // arrows
  s.addText("TRUE →",{x:4.4,y:2.75,w:1.7,h:0.5,fontFace:BODY,fontSize:14,bold:true,color:GREEN,valign:"middle"});
  s.addText("FALSE →",{x:4.4,y:3.65,w:1.7,h:0.5,fontFace:BODY,fontSize:14,bold:true,color:RED,valign:"middle"});
  card(s,6.2,2.4,6.5,1.05,WHITE);
  s.addText("Run the code inside { }",{x:6.5,y:2.4,w:6,h:1.05,fontFace:BODY,fontSize:17,bold:true,color:GREEN,valign:"middle"});
  card(s,6.2,3.6,6.5,1.05,WHITE);
  s.addText("Skip the block, move on",{x:6.5,y:3.6,w:6,h:1.05,fontFace:BODY,fontSize:17,bold:true,color:RED,valign:"middle"});
  s.addText("Either way, the program continues with whatever comes after the if.",
    {x:0.6,y:5.4,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:MUTE,align:"center"});
  s.addNotes("Draw this flow on the board too. The single most important idea: TRUE runs the block, FALSE skips it, and either way the program keeps going afterward. Walk a finger through both paths slowly.");
}

/* ---------------- 8 — IF EXAMPLE ---------------- */
{
  const s = slide();
  header(s, "if — Worked Example");
  code(s,0.6,1.85,7.0,2.6,[
    {text:"int age = 20;",options:{color:"F4C77B",breakLine:true}},
    {text:"if (age >= 18) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << \"You can vote!\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:true}},
    {text:"cout << \" Done.\";",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,7.75,1.85,5.0,2.6,CARD);
  s.addText("Trace it",{x:8.05,y:2.05,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"age is 20\n",options:{fontSize:14,color:INK,breakLine:true,paraSpaceAfter:4}},
    {text:"20 >= 18 → true\n",options:{fontSize:14,color:GREEN,breakLine:true,paraSpaceAfter:4}},
    {text:"so the block runs",options:{fontSize:14,color:INK}},
  ],{x:8.05,y:2.5,w:4.5,h:1.8,fontFace:BODY,valign:"top"});
  card(s,0.6,4.75,12.15,1.15,DARK);
  s.addText("Output:",{x:1.0,y:4.75,w:1.4,h:1.15,fontFace:BODY,fontSize:15,bold:true,color:SEA,valign:"middle"});
  s.addText("You can vote! Done.",{x:2.3,y:4.75,w:9.5,h:1.15,fontFace:MONO,fontSize:16,color:"5AE68A",valign:"middle"});
  s.addNotes("Trace it out loud, line by line: set age, check the condition, decide, run or skip. Note ' Done.' prints either way because it's OUTSIDE the if. Then ask: what if age were 15? (condition false, only ' Done.' prints). Change it live to prove it.");
}

/* ---------------- 9 — DIVIDER: IF-ELSE ---------------- */
divider("if - else", "02", "Two paths: one when true, one when false").addNotes(
  "Ask: 'What if we want to do something when the condition is FALSE too?' That's else.");

/* ---------------- 10 — IF-ELSE ---------------- */
{
  const s = slide();
  header(s, "if - else — Choose One of Two");
  code(s,0.6,1.85,7.0,3.0,[
    {text:"if (score >= 75) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << \"Passed\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"} else {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << \"Failed\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,7.75,1.85,5.0,3.0,CARD);
  s.addText("One or the other",{x:8.05,y:2.05,w:4.5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"true  → ",options:{fontFace:MONO,fontSize:14,bold:true,color:GREEN}},
    {text:"runs the if block\n\n",options:{fontSize:14,color:INK,breakLine:true}},
    {text:"false → ",options:{fontFace:MONO,fontSize:14,bold:true,color:RED}},
    {text:"runs the else block\n\n",options:{fontSize:14,color:INK,breakLine:true}},
    {text:"Exactly ONE block runs — never both.",options:{fontSize:13.5,italic:true,color:MUTE}},
  ],{x:8.05,y:2.55,w:4.5,h:2.2,fontFace:BODY,valign:"top"});
  s.addText("else has no condition of its own — it's the \"otherwise\" path.",
    {x:0.6,y:5.15,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("Key idea: with if-else, exactly ONE path runs, never both, never neither. else is the 'otherwise'. Trace with score = 45 (Failed) and score = 90 (Passed). The fork-in-the-road analogy works well.");
}

/* ---------------- 11 — DIVIDER: MULTI ---------------- */
divider("Many Choices", "03", "if - else if - else for several cases").addNotes(
  "Two paths aren't always enough — grades have many bands. Enter the else-if chain.");

/* ---------------- 12 — ELSE IF CHAIN ---------------- */
{
  const s = slide();
  header(s, "if - else if - else");
  code(s,0.6,1.8,7.2,3.6,[
    {text:"if (grade >= 90) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << \"Excellent\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"} else if (grade >= 75) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << \"Passed\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"} else {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << \"Failed\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,7.95,1.8,4.8,3.6,CARD);
  s.addText("How it works",{x:8.25,y:2.0,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"C++ checks each condition in order, top to bottom.\n\n",options:{fontSize:14,color:INK,breakLine:true}},
    {text:"The FIRST one that is true runs — the rest are skipped.\n\n",options:{fontSize:14,color:INK,breakLine:true}},
    {text:"else catches everything left over.",options:{fontSize:14,color:MUTE}},
  ],{x:8.25,y:2.45,w:4.3,h:2.9,fontFace:BODY,valign:"top"});
  s.addNotes("Emphasize 'first true wins, then it stops checking'. Walk grade = 92 (Excellent), grade = 80 (Passed — note it also is >= anything below, but the chain stops at the first match), grade = 60 (Failed). This 'stops at first true' behavior is the key insight.");
}

/* ---------------- 13 — ORDER MATTERS ---------------- */
{
  const s = slide();
  header(s, "Order Matters in the Chain");
  card(s,0.6,1.9,6.0,4.3,REDBG);
  s.addText("Wrong order",{x:0.95,y:2.1,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:RED});
  code(s,0.95,2.55,5.1,1.7,[
    {text:"if (grade >= 75)",options:{color:"E8F4F6",breakLine:true}},
    {text:"   cout << \"Passed\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"else if (grade >= 90)",options:{color:"F6A5A0",breakLine:true}},
    {text:"   cout << \"Excellent\";",options:{color:"F6A5A0",breakLine:false}},
  ]);
  s.addText("A grade of 95 prints \"Passed\" — it matched the first line, so \"Excellent\" is never reached!",
    {x:0.95,y:4.4,w:5.1,h:1.5,fontFace:BODY,fontSize:13.5,color:REDINK,valign:"top"});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("Right order",{x:7.3,y:2.1,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:GREEN});
  code(s,7.3,2.55,5.1,1.7,[
    {text:"if (grade >= 90)",options:{color:"E8F4F6",breakLine:true}},
    {text:"   cout << \"Excellent\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"else if (grade >= 75)",options:{color:"E8F4F6",breakLine:true}},
    {text:"   cout << \"Passed\";",options:{color:"E8F4F6",breakLine:false}},
  ]);
  s.addText("Check the strictest (highest) condition first, then work downward.",
    {x:7.3,y:4.4,w:5.1,h:1.5,fontFace:BODY,fontSize:13.5,color:MUTE,valign:"top"});
  s.addNotes("A subtle logic trap that matters for this cohort. Because the chain stops at the first true condition, you must check the HIGHEST/strictest band first. Trace 95 through both versions to show the wrong one prints 'Passed'. This is exactly the kind of ordered reasoning the diagnostics flagged as weak.");
}

/* ---------------- 14 — DIVIDER: COMBINING ---------------- */
divider("Combining Conditions", "04", "Using && , || , and ! inside an if").addNotes(
  "Recall Week 3's logical operators. Now we put them to work as the condition of an if.");

/* ---------------- 15 — COMBINING ---------------- */
{
  const s = slide();
  header(s, "Conditions with && , || , !");
  const rows=[
    ["if (age >= 18 && registered)","BOTH true → may vote"],
    ["if (isVIP || hasTicket)","EITHER true → may enter"],
    ["if (!raining)","raining is false → go out"],
  ];
  rows.forEach((r,i)=>{
    const cy=1.95+i*1.25;
    card(s,0.6,cy,6.8,1.05,CODEBG);
    s.addText(r[0],{x:0.9,y:cy,w:6.3,h:1.05,fontFace:MONO,fontSize:14.5,color:"F4C77B",valign:"middle"});
    s.addText("→",{x:7.5,y:cy,w:0.5,h:1.05,fontFace:BODY,fontSize:22,bold:true,color:AMBER,align:"center",valign:"middle"});
    s.addText(r[1],{x:8.1,y:cy,w:4.6,h:1.05,fontFace:BODY,fontSize:15,color:INK,valign:"middle"});
  });
  s.addText("The condition can be as simple or as combined as the decision needs.",
    {x:0.6,y:5.9,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL,align:"center"});
  s.addNotes("Read each in plain English before the code: 'if you are 18 AND registered', 'if VIP OR you have a ticket', 'if it is NOT raining'. The condition inside ( ) is just a true/false expression — it can use the logical operators from Week 3. Keep it verbal and concrete.");
}

/* ---------------- 16 — SWITCH (BONUS) ---------------- */
{
  const s = slide();
  header(s, "Bonus: switch for Fixed Choices");
  code(s,0.6,1.85,7.2,3.7,[
    {text:"switch (choice) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"  case 1: cout << \"Coffee\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"          break;",options:{color:"F4C77B",breakLine:true}},
    {text:"  case 2: cout << \"Tea\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"          break;",options:{color:"F4C77B",breakLine:true}},
    {text:"  default: cout << \"Invalid\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,7.95,1.85,4.8,3.7,CARD);
  s.addText("When to use it",{x:8.25,y:2.05,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"Good for picking from a few EXACT values (menu choices 1, 2, 3…).\n\n",options:{fontSize:13.5,color:INK,breakLine:true}},
    {text:"break stops it from falling into the next case.\n\n",options:{fontSize:13.5,color:INK,breakLine:true}},
    {text:"default is the \"none of these\" path.",options:{fontSize:13.5,color:MUTE}},
  ],{x:8.25,y:2.5,w:4.3,h:3.0,fontFace:BODY,valign:"top"});
  s.addNotes("Introduce switch lightly as an alternative for menu-style choices with exact values. Don't overload — if-else is the workhorse. The main gotcha to mention: forgetting break makes it 'fall through' to the next case. Keep this slide brief.");
}

/* ---------------- 17 — COMMON MISTAKES ---------------- */
{
  const s = slide();
  header(s, "Common Mistakes to Avoid");
  const rows=[["if (age = 18)","Use == to compare: if (age == 18)"],["if (x > 5);  ← semicolon","Remove the ; — it ends the if early"],["Two lines but no { }","Wrap multiple lines in braces { }"],["Loose else-if order","Check the highest condition first"]];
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
  s.addNotes("The top two are the deadliest: = instead of == (assigns instead of compares, and the condition becomes always-true), and a stray semicolon after if(...) which makes the block run no matter what. Both compile without errors, so they're sneaky. Show each live.");
}

/* ---------------- 18 — TRACE PRACTICE ---------------- */
{
  const s = slide();
  header(s, "Predict the Output");
  s.addText("Trace each program by hand. What prints?",{x:0.6,y:1.6,w:12,h:0.4,fontFace:BODY,fontSize:15,color:INK});
  code(s,0.6,2.15,5.9,2.6,[
    {text:"int n = 7;",options:{color:"F4C77B",breakLine:true}},
    {text:"if (n % 2 == 0)",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << \"Even\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"else",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << \"Odd\";",options:{color:"E8F4F6",breakLine:false}},
  ]);
  code(s,6.85,2.15,5.9,2.6,[
    {text:"int x = 80;",options:{color:"F4C77B",breakLine:true}},
    {text:"if (x >= 90) cout << \"A\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"else if (x >= 75)",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << \"B\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"else cout << \"F\";",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,0.6,5.0,5.9,0.95,CARD);
  s.addText([{text:"Answer:  ",options:{bold:true,color:TEAL,fontSize:15}},{text:"Odd   (7 % 2 is 1, not 0)",options:{color:INK,fontSize:15}}],{x:0.9,y:5.0,w:5.4,h:0.95,valign:"middle",fontFace:BODY});
  card(s,6.85,5.0,5.9,0.95,CARD);
  s.addText([{text:"Answer:  ",options:{bold:true,color:TEAL,fontSize:15}},{text:"B   (80 is not ≥90, but ≥75)",options:{color:INK,fontSize:15}}],{x:7.15,y:5.0,w:5.4,h:0.95,valign:"middle",fontFace:BODY});
  s.addNotes("Do these together — cover the answers first and have the class predict. This tracing skill is the heart of the lesson and the cohort's weak point. Left one revisits modulo (7%2 = 1 → Odd). Right one shows the else-if picking the first true band. Reveal answers only after they commit.");
}

/* ---------------- 19 — HANDS ON ---------------- */
{
  const s = slide();
  header(s, "Your Turn — Grade Checker");
  card(s,0.6,1.85,6.05,4.5,WHITE);
  s.addText("Task",{x:0.95,y:2.1,w:5,h:0.45,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  s.addText(bullets([
    "Ask the user for a grade (0–100).",
    "If 90+  → print \"Excellent\".",
    "Else if 75+  → print \"Passed\".",
    "Otherwise → print \"Failed\".",
  ],{fontSize:14.5}),{x:0.95,y:2.55,w:5.4,h:3.2,valign:"top"});
  card(s,6.85,1.85,5.9,4.5,CARD);
  s.addText("Starter",{x:7.2,y:2.05,w:5,h:0.45,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  code(s,7.2,2.55,5.25,3.4,[
    {text:"int grade;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << \"Grade: \";",options:{color:"E8F4F6",breakLine:true}},
    {text:"cin >> grade;",options:{color:"F4C77B",breakLine:true}},
    {text:"if (grade >= 90) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << \"Excellent\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"} // add else if / else",options:{color:"6F9BB0",breakLine:false}},
  ]);
  s.addNotes("Hands-on in class; pair students without a PC. The most common bugs will be = vs ==, wrong band order, and missing braces. Encourage them to test several grades (95, 80, 60) to check every path. Fast finishers can add a 'below 0 or above 100 is invalid' check with logical operators.");
}

/* ---------------- 20 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Recap — What We Learned Today");
  const items=[
    ["if","run a block only when true"],
    ["if - else","one path or the other"],
    ["else if chain","many cases; first true wins"],
    ["Order matters","check strictest condition first"],
    ["&& || !","combine conditions in the ( )"],
    ["= vs ==","== compares inside a condition"],
  ];
  const cols=2, cw=5.9, ch=1.3, x0=0.6, y0=1.75, gx=0.35, gy=0.28;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.28,cy+0.35,0.6,SEA,"✓");
    s.addText(it[0],{x:cx+1.05,y:cy+0.15,w:cw-1.2,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:INK});
    s.addText(it[1],{x:cx+1.05,y:cy+0.66,w:cw-1.2,h:0.55,fontFace:BODY,fontSize:12.5,color:MUTE});
  });
  s.addNotes("Recap by asking, not telling. Re-hit the two traps: = vs == and else-if order. Praise them — decision-making is a big leap; their programs can now behave differently in different situations.");
}

/* ---------------- 21 — CHECKPOINT + REVIEW ---------------- */
{
  const s = slide();
  header(s, "Review & Think Deeper");
  card(s,0.6,1.6,12.15,1.15,CARD);
  badge(s,0.9,1.85,0.65,AMBER,"?",DARK);
  s.addText([
    {text:"Checkpoint:  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"In an if-else, can BOTH blocks run? Can NEITHER run? Explain.",options:{color:INK,fontSize:16}},
  ],{x:1.75,y:1.6,w:10.7,h:1.15,fontFace:BODY,valign:"middle"});
  s.addText("Think deeper — discuss with a seatmate:",{x:0.7,y:2.95,w:11,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:MUTE});
  const qs=[
    "Why does if (age = 18) behave differently from if (age == 18)?",
    "In an else-if chain, why must the highest grade be checked first?",
    "Write a condition for: 'the number is between 1 and 10' (use &&).",
    "When would you use if-else instead of two separate if statements?",
    "Give a real app decision and write it as an IF-THEN sentence.",
  ];
  card(s,0.6,3.4,12.15,3.15,WHITE);
  s.addText(qs.map((q,i)=>({text:q,options:{bullet:{indent:20},breakLine:i!==qs.length-1,paraSpaceAfter:10,fontFace:BODY,fontSize:15,color:INK}})),
    {x:1.0,y:3.65,w:11.4,h:2.7,valign:"top"});
  s.addNotes("Checkpoint first (if-else: exactly one runs — never both, never neither). Questions are think/pair/share. Q1 (= vs ==) and Q2 (order) reinforce today's traps; Q3 (1 && 10) builds combined-condition reasoning the diagnostics flagged. Reward clear reasoning over perfect syntax.");
}

/* ---------------- 22 — NEXT WEEK PRIMER ---------------- */
{
  const s = slide(true);
  s.addText("See You Next Week!",{x:0.8,y:1.4,w:11.7,h:0.9,fontFace:HEAD,fontSize:40,bold:true,color:WHITE});
  s.addText("Week 7 — Functions",{x:0.82,y:2.5,w:11.7,h:0.6,fontFace:BODY,fontSize:22,color:SEA});
  s.addText("We'll package code into reusable named blocks — write once, use many times.",
    {x:0.82,y:3.2,w:11.5,h:0.6,fontFace:BODY,fontSize:16,italic:true,color:"CFE9EC"});
  card(s,0.8,4.2,11.7,2.1,"0C384A");
  s.addText("Think about this before next week:",{x:1.1,y:4.4,w:11,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"A microwave has one \"Popcorn\" button. You press it and it does a whole series of steps — you don't re-enter them each time.\n",options:{fontSize:15,color:"E8F4F6",breakLine:true,paraSpaceAfter:8}},
    {text:"How might a program bundle a set of steps under one name you can \"press\" whenever you need it?",options:{fontSize:15,italic:true,color:"9FD9DD"}},
  ],{x:1.1,y:4.85,w:11.2,h:1.3,fontFace:BODY,valign:"top"});
  s.addNotes("End on curiosity, no home coding. The microwave 'Popcorn' button previews functions: one name that runs a bundle of steps, reusable any time. It connects to the modular-programming theme of CLO 2, which Week 7 introduces. Leave them feeling capable.");
}

p.writeFile({ fileName: "/sessions/magical-cool-shannon/mnt/outputs/Week06_Conditional_Statements.pptx" }).then(f=>console.log("WROTE", f, "slides:", n));
