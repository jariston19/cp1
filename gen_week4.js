const pptxgen = require("pptxgenjs");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "ITC 12";
p.title = "Computer Programming 1 - Week 4";

const DARK = "04293A", TEAL = "046E8F", SEA = "0F9D9D", AMBER = "F4A81D";
const INK = "1F3540", MUTE = "6A7C84", WHITE = "FFFFFF";
const CARD = "F2F8F9", LINEC = "D8E6EA", CODEBG = "062A3A", RED = "C0392B", REDBG = "FBEEEC", REDINK = "92392B";
const HEAD = "Cambria", BODY = "Calibri", MONO = "Courier New";
const WK = "W4";

let n = 0;
function slide(dark) {
  n++;
  const s = p.addSlide();
  s.background = { color: dark ? DARK : WHITE };
  if (!dark) {
    s.addText("ITC 12 · Computer Programming 1 · Week 4", { x:0.5, y:7.08, w:8, h:0.3, fontFace:BODY, fontSize:9, color:MUTE });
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
  s.addText("Strings", { x:0.8, y:2.05, w:11.7, h:1.3, fontFace:HEAD, fontSize:52, bold:true, color:WHITE });
  s.addText("Week 4 — Working with text: names, words, and sentences",
    { x:0.82, y:3.45, w:11.7, h:0.6, fontFace:BODY, fontSize:18, italic:true, color:"CFE9EC" });
  badge(s, 0.85, 4.65, 0.55, AMBER, "4", DARK);
  s.addText("Not everything is a number — a lot of data is text.",
    { x:1.55, y:4.65, w:10.8, h:0.55, fontFace:BODY, fontSize:15, color:"9FD9DD", valign:"middle" });
  s.addText("Southland College · School of Engineering, Computer Studies and Architecture",
    { x:0.82, y:6.6, w:11.7, h:0.4, fontFace:BODY, fontSize:12, color:"7FB6BC" });
  s.addNotes("INSTRUCTOR NOTE (cohort): Low Preparedness group — English/reading ~40%, so keep examples concrete and text light. Strings are friendly and visual, a nice change after operators. Open with the sign-up scenario from last week: joining a first and last name into a full greeting. This is also the last topic before the Preliminary Exam (next week) — mention that up front.");
}

/* ---------------- 2 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Last Meeting — Quick Recap");
  const items=[
    ["cout / cin","<< sends out · >> reads in"],
    ["Arithmetic","+  -  *  /  %"],
    ["= vs ==","one assigns · two compares"],
    ["Logical","&& (and) · || (or) · ! (not)"],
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
    {text:"A sign-up form asks for your first name and last name separately. How could a program join them into one full name? Today we find out.",options:{color:INK,fontSize:16}},
  ],{x:1.85,y:4.95,w:10.6,h:1.4,fontFace:BODY,valign:"middle"});
  s.addNotes("Active recall on the cards. Then the sign-up warm-up leads into strings: joining first + last name is 'concatenation', which we'll reach mid-lesson. Also gently remind them the Preliminary Exam is next week, covering Weeks 1-4.");
}

/* ---------------- 3 — OBJECTIVES ---------------- */
{
  const s = slide();
  header(s, "Today's Learning Objectives");
  card(s,0.6,1.7,7.7,4.9,WHITE);
  s.addText("By the end of this meeting, you will be able to:", {x:0.95,y:1.95,w:7,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  const objs=[
    "Declare and initialize string variables for text.",
    "Read text input with cin >> and with getline.",
    "Join strings together (concatenation) using + .",
    "Find a string's length and compare two strings.",
    "Use simple string operations to process text.",
  ];
  s.addText(bullets(objs,{fontSize:15,color:INK,paraSpaceAfter:11}), {x:0.95,y:2.5,w:7,h:3.9,valign:"top"});
  card(s,8.6,1.7,4.2,4.9,CARD);
  s.addText("Curriculum Alignment",{x:8.9,y:1.95,w:3.6,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  badge(s,8.9,2.55,0.7,AMBER,"CLO 1",DARK);
  s.addText([
    {text:"CLO 1\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain fundamental computing concepts used in basic C++ programs, including handling different kinds of data.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:9.75,y:2.5,w:2.85,h:1.5,valign:"top",fontFace:BODY});
  s.addText([
    {text:"Week 4 ILO\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain the use of string variables and common string operations in processing textual data.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:8.9,y:4.25,w:3.7,h:2.1,valign:"top",fontFace:BODY});
  s.addNotes("Read aloud. Frame strings as 'data that is text'. Reassure: this week is lighter than operators — strings are intuitive and easy to see working.");
}

/* ---------------- 4 — WHERE STRINGS FIT ---------------- */
{
  const s = slide();
  header(s, "Text is Data, Too");
  card(s,0.6,1.8,12.15,1.5,CARD);
  s.addText("Numbers aren't the only kind of data. Names, messages, addresses, and passwords are all TEXT — and text is stored in strings.",
    {x:1.0,y:1.8,w:11.4,h:1.5,fontFace:BODY,fontSize:18,bold:true,color:INK,valign:"middle"});
  const ex=[["Names","\"Juan Dela Cruz\""],["Messages","\"Welcome back!\""],["Addresses","\"123 Mabini St.\""]];
  ex.forEach((e,i)=>{
    const cx=0.6+i*4.15;
    card(s,cx,3.65,3.85,2.3,WHITE);
    badge(s,cx+0.3,cy0(),0.6,[TEAL,SEA,AMBER][i],"“",i===2?DARK:WHITE);
    s.addText(e[0],{x:cx+1.05,y:3.9,w:2.6,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:INK});
    s.addText(e[1],{x:cx+0.35,y:4.65,w:3.15,h:1.1,fontFace:MONO,fontSize:14,color:MUTE,valign:"top"});
  });
  function cy0(){return 3.85;}
  s.addNotes("Ground it in their world: everything they type into apps — names, chats, captions, passwords — is text handled as strings. Numbers were Weeks 2-3; now we handle the other huge category of data.");
}

/* ---------------- 5 — DIVIDER: BASICS ---------------- */
divider("Working with Strings", "01", "Declaring text and reading it from the user").addNotes(
  "Quick recall: from Week 2, which data type holds text? (string). Today we go deeper.");

/* ---------------- 6 — WHAT IS A STRING ---------------- */
{
  const s = slide();
  header(s, "What is a String?");
  card(s,0.6,1.9,6.0,4.3,WHITE);
  s.addText("A string is a piece of text — a sequence of characters like letters, spaces, and symbols.",
    {x:0.95,y:2.15,w:5.3,h:1.4,fontFace:BODY,fontSize:18,color:INK,valign:"top"});
  s.addText([
    {text:"Text goes inside DOUBLE quotes:\n",options:{fontSize:15,bold:true,color:TEAL,breakLine:true,paraSpaceAfter:6}},
    {text:"\"Juan\",  \"Hello!\",  \"Room 204\"",options:{fontSize:15,fontFace:MONO,color:MUTE}},
  ],{x:0.95,y:3.7,w:5.3,h:1.6,fontFace:BODY,valign:"top"});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("Remember to include it",{x:7.3,y:2.15,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText("To use strings, add this line at the top of your program:",{x:7.3,y:2.75,w:5.1,h:0.7,fontFace:BODY,fontSize:14,color:MUTE});
  code(s,7.3,3.5,5.1,0.8,[{text:"#include <string>",options:{color:"7FD4E0"}}]);
  s.addText("(with #include <iostream> and using namespace std;)",{x:7.3,y:4.5,w:5.1,h:0.6,fontFace:BODY,fontSize:12.5,italic:true,color:MUTE,valign:"top"});
  s.addNotes("Recap from Week 2: string = text, double quotes. New detail: we add #include <string> at the top so C++ knows the string tools. Remind them a string can be one letter, a word, or a whole sentence — any text.");
}

/* ---------------- 7 — DECLARING STRINGS ---------------- */
{
  const s = slide();
  header(s, "Declaring & Using Strings");
  code(s,0.6,1.85,7.7,3.0,[
    {text:"string firstName = \"Juan\";",options:{color:"F4C77B",breakLine:true}},
    {text:"string greeting = \"Welcome!\";",options:{color:"F4C77B",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"cout << greeting << endl;",options:{color:"E8F4F6",breakLine:true}},
    {text:"cout << \"Hi, \" << firstName;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.5,1.85,4.25,3.0,DARK);
  s.addText("Output",{x:8.8,y:2.05,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:SEA});
  s.addShape("rect",{x:8.8,y:2.55,w:3.65,h:2.0,fill:{color:"000000"}});
  s.addText("Welcome!\nHi, Juan",{x:9.0,y:2.7,w:3.4,h:1.7,fontFace:MONO,fontSize:15,color:"5AE68A",valign:"top"});
  s.addText("Same pattern as any variable:  type  name = value;  — the type is just string.",
    {x:0.6,y:5.2,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("Reassure: declaring a string is the SAME pattern they already know (type name = value). Nothing new except the word 'string' and double quotes. Live-code it and print a couple of strings.");
}

/* ---------------- 8 — cin >> ONE WORD ---------------- */
{
  const s = slide();
  header(s, "Reading Text with cin >>");
  code(s,0.6,1.9,7.0,2.2,[
    {text:"string name;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << \"Your name: \";",options:{color:"E8F4F6",breakLine:true}},
    {text:"cin >> name;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << \"Hello, \" << name;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,7.75,1.9,5.0,2.2,DARK);
  s.addText("If the user types:  Juan Cruz",{x:8.05,y:2.1,w:4.4,h:0.4,fontFace:BODY,fontSize:13,bold:true,color:SEA});
  s.addShape("rect",{x:8.05,y:2.55,w:4.4,h:1.4,fill:{color:"000000"}});
  s.addText("Hello, Juan",{x:8.25,y:2.7,w:4.0,h:1.1,fontFace:MONO,fontSize:15,color:"5AE68A",valign:"top"});
  card(s,0.6,4.4,12.15,1.7,REDBG);
  s.addText([
    {text:"Watch out:  ",options:{bold:true,color:RED,fontSize:16}},
    {text:"cin >> stops reading at the first SPACE. It only captures one word — so \"Juan Cruz\" becomes just \"Juan\".",options:{color:REDINK,fontSize:16}},
  ],{x:1.0,y:4.4,w:11.4,h:1.7,fontFace:BODY,valign:"middle"});
  s.addNotes("Demo this live and let it 'fail' — type a full name, watch it grab only the first word. This surprise sets up the need for getline on the next slide. Errors like this are great teaching moments; frame it as 'the tool has a limit, so we use a better tool'.");
}

/* ---------------- 9 — getline ---------------- */
{
  const s = slide();
  header(s, "Reading a Full Line with getline");
  s.addText("To read a whole line — including spaces — use getline instead of cin >> .",
    {x:0.6,y:1.7,w:12,h:0.5,fontFace:BODY,fontSize:17,color:INK});
  code(s,0.6,2.4,7.7,2.4,[
    {text:"string fullName;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << \"Full name: \";",options:{color:"E8F4F6",breakLine:true}},
    {text:"getline(cin, fullName);",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << \"Hello, \" << fullName;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.5,2.4,4.25,2.4,DARK);
  s.addText("Types: Juan Dela Cruz",{x:8.8,y:2.6,w:3.7,h:0.4,fontFace:BODY,fontSize:13,bold:true,color:SEA});
  s.addShape("rect",{x:8.8,y:3.05,w:3.65,h:1.55,fill:{color:"000000"}});
  s.addText("Hello, Juan Dela Cruz",{x:9.0,y:3.2,w:3.4,h:1.3,fontFace:MONO,fontSize:13,color:"5AE68A",valign:"top"});
  s.addText("getline(cin, variable);  reads everything the user types until they press Enter.",
    {x:0.6,y:5.15,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("getline captures the WHOLE line, spaces included — perfect for full names and sentences. Note the syntax is different: getline(cin, variable), not cin >>. (If mixing cin >> and getline in one program, a stray newline can be skipped — for today keep getline programs on their own to avoid that snag.)");
}

/* ---------------- 10 — DIVIDER: OPERATIONS ---------------- */
divider("String Operations", "02", "Joining, measuring, and comparing text").addNotes(
  "Now the fun part: doing useful things WITH text. Start with joining — the answer to the sign-up warm-up.");

/* ---------------- 11 — CONCATENATION ---------------- */
{
  const s = slide();
  header(s, "Joining Strings — Concatenation");
  card(s,0.6,1.58,12.15,1.05,CARD);
  s.addText([
    {text:"Concatenation  ",options:{bold:true,fontSize:16,color:TEAL}},
    {text:"— joining two or more strings end-to-end to form one longer string. In C++ we do it with the  +  operator.",options:{fontSize:16,color:INK}},
  ],{x:1.0,y:1.58,w:11.4,h:1.05,fontFace:BODY,valign:"middle"});
  code(s,0.6,2.85,7.7,2.4,[
    {text:"string first = \"Juan\";",options:{color:"F4C77B",breakLine:true}},
    {text:"string last  = \"Cruz\";",options:{color:"F4C77B",breakLine:true}},
    {text:"string full = first + \" \" + last;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << full;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.5,2.85,4.25,2.4,DARK);
  s.addText("Output",{x:8.8,y:3.02,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:SEA});
  s.addShape("rect",{x:8.8,y:3.5,w:3.65,h:1.55,fill:{color:"000000"}});
  s.addText("Juan Cruz",{x:9.0,y:3.65,w:3.4,h:1.3,fontFace:MONO,fontSize:15,color:"5AE68A",valign:"top"});
  s.addText("Note the  \" \"  in the middle — that space keeps the words from sticking together as \"JuanCruz\".",
    {x:0.6,y:5.5,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("This answers the sign-up warm-up: first + \" \" + last builds the full name. The space string \" \" is the detail students forget — without it you get 'JuanCruz'. Analogy: gluing word-cards together; you slip a blank card between them for the gap.");
}

/* ---------------- 12 — JOIN vs ADD ---------------- */
{
  const s = slide();
  header(s, "Careful: Joining vs Adding");
  card(s,0.6,1.9,6.0,4.3,WHITE);
  s.addText("With strings, + means JOIN (not math).",{x:0.95,y:2.15,w:5.3,h:0.6,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  code(s,0.95,2.85,5.1,1.1,[{text:"\"5\" + \"3\"  ",options:{color:"F4C77B"}},{text:"// \"53\"",options:{color:"9FE0B0"}}]);
  s.addText("Two text pieces get stuck together — not added.",{x:0.95,y:4.05,w:5.1,h:0.8,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("To show text AND a number",{x:7.3,y:2.15,w:5.3,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  s.addText("Don't glue a number onto a string with +. Instead, print them together with << :",{x:7.3,y:2.7,w:5.1,h:0.9,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  code(s,7.3,3.65,5.1,1.1,[{text:"cout << name << \" is \"",options:{color:"E8F4F6",breakLine:true}},{text:"     << age;",options:{color:"E8F4F6"}}]);
  s.addNotes("A subtle but important point: '5' and '3' as text join into '53', they don't add to 8. Rule of thumb for now: use + to join text-with-text; use cout << to display text alongside numbers. Don't go deep into to_string — keep it to this simple guidance.");
}

/* ---------------- 13 — LENGTH ---------------- */
{
  const s = slide();
  header(s, "How Long is a String?");
  card(s,0.6,1.9,6.0,4.3,WHITE);
  s.addText(".length() counts the characters in a string.",{x:0.95,y:2.15,w:5.3,h:0.7,fontFace:BODY,fontSize:17,bold:true,color:INK});
  code(s,0.95,2.9,5.1,1.6,[
    {text:"string name = \"Juan\";",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << name.length();",options:{color:"E8F4F6",breakLine:true}},
    {text:"// prints 4",options:{color:"6F9BB0",breakLine:false}},
  ]);
  s.addText("Spaces and symbols count too!",{x:0.95,y:4.65,w:5.1,h:0.5,fontFace:BODY,fontSize:14,italic:true,color:TEAL});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("Attach it to the string",{x:7.3,y:2.15,w:5,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  s.addText([
    {text:"Write the string's name, a dot, then length():\n\n",options:{fontSize:14,color:MUTE,breakLine:true}},
    {text:"name.length()",options:{fontFace:MONO,fontSize:16,bold:true,color:INK,breakLine:true}},
    {text:"\nThink of it as asking the string, 'how many characters are you?'",options:{fontSize:14,color:MUTE}},
  ],{x:7.3,y:2.7,w:5.1,h:3.0,fontFace:BODY,valign:"top"});
  s.addNotes("Introduce dot-notation gently: name.length() is 'ask the name string for its length'. The dot means 'this belongs to that string'. Good moment to note the count includes spaces — \"Juan Cruz\".length() is 9, not 8.");
}

/* ---------------- 14 — COMPARING STRINGS ---------------- */
{
  const s = slide();
  header(s, "Comparing Strings");
  s.addText("Use == and != to check if two strings are the same text (remember Week 3!).",
    {x:0.6,y:1.7,w:12,h:0.5,fontFace:BODY,fontSize:17,color:INK});
  const rows=[
    ["\"cat\" == \"cat\"","true","exactly the same"],
    ["\"cat\" == \"Cat\"","false","capital C is different!"],
    ["\"yes\" != \"no\"","true","they are not equal"],
  ];
  rows.forEach((r,i)=>{
    const cy=2.5+i*1.2;
    card(s,0.6,cy,6.6,1.0,CODEBG);
    s.addText(r[0],{x:0.9,y:cy,w:6.1,h:1.0,fontFace:MONO,fontSize:15,color:"F4C77B",valign:"middle"});
    s.addText("→",{x:7.3,y:cy,w:0.5,h:1.0,fontFace:BODY,fontSize:22,bold:true,color:AMBER,align:"center",valign:"middle"});
    s.addText(r[1],{x:7.85,y:cy,w:1.4,h:1.0,fontFace:MONO,fontSize:16,bold:true,color:r[1]==="true"?"1E7B4F":RED,valign:"middle"});
    s.addText(r[2],{x:9.3,y:cy,w:3.3,h:1.0,fontFace:BODY,fontSize:14,color:INK,valign:"middle"});
  });
  s.addText("Strings are case-sensitive: \"Cat\" and \"cat\" are NOT the same.",
    {x:0.6,y:6.3,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL,align:"center"});
  s.addNotes("Reuse Week 3's == vs = point: == compares. Big beginner gotcha: strings are case-sensitive, so 'Cat' != 'cat'. This matters for things like password or menu-choice checks later. Read each row as a yes/no question and let the class answer first.");
}

/* ---------------- 15 — INDEXING ---------------- */
{
  const s = slide();
  header(s, "Reaching One Character");
  card(s,0.6,1.9,6.2,4.3,WHITE);
  s.addText("Each character has a position number, starting at 0.",{x:0.95,y:2.1,w:5.5,h:0.7,fontFace:BODY,fontSize:17,bold:true,color:INK});
  code(s,0.95,2.85,5.3,1.3,[
    {text:"string name = \"Juan\";",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << name[0];  ",options:{color:"E8F4F6"}},{text:"// J",options:{color:"6F9BB0"}},
  ]);
  s.addText("name[0] is the FIRST character, not name[1].",{x:0.95,y:4.35,w:5.3,h:0.6,fontFace:BODY,fontSize:14,italic:true,color:TEAL});
  // position diagram
  card(s,7.15,1.9,5.6,4.3,CARD);
  s.addText("Positions in \"Juan\"",{x:7.45,y:2.15,w:5,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  const chars=["J","u","a","n"];
  chars.forEach((c,i)=>{
    const bx=7.55+i*1.15;
    s.addShape("roundRect",{x:bx,y:2.9,w:0.95,h:0.95,rectRadius:0.05,fill:{color:WHITE},line:{color:TEAL,width:1.5}});
    s.addText(c,{x:bx,y:2.9,w:0.95,h:0.95,align:"center",valign:"middle",fontFace:MONO,fontSize:20,bold:true,color:INK});
    s.addText(String(i),{x:bx,y:3.95,w:0.95,h:0.5,align:"center",fontFace:MONO,fontSize:16,bold:true,color:AMBER});
  });
  s.addText("Counting starts at 0 — this trips up almost everyone at first.",{x:7.45,y:4.9,w:5.1,h:0.8,fontFace:BODY,fontSize:13,italic:true,color:MUTE,valign:"top"});
  s.addNotes("Zero-based indexing is a classic beginner hurdle — plant it now, gently. Point at the diagram: the FIRST box is position 0. Analogy: like a ground floor being 'floor 0' in some buildings. We'll rely on this idea again in arrays (Week 9), so it's worth the time.");
}

/* ---------------- 16 — PUTTING IT TOGETHER ---------------- */
{
  const s = slide();
  header(s, "Putting It Together");
  code(s,0.6,1.8,7.7,4.4,[
    {text:"#include <iostream>",options:{color:"7FD4E0",breakLine:true}},
    {text:"#include <string>",options:{color:"7FD4E0",breakLine:true}},
    {text:"using namespace std;",options:{color:"7FD4E0",breakLine:true}},
    {text:"int main() {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    string first, last;",options:{color:"F4C77B",breakLine:true}},
    {text:"    cout << \"First: \"; cin >> first;",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << \"Last: \";  cin >> last;",options:{color:"E8F4F6",breakLine:true}},
    {text:"    string full = first + \" \" + last;",options:{color:"F4C77B",breakLine:true}},
    {text:"    cout << \"Welcome, \" << full << \"!\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.5,1.8,4.25,2.5,DARK);
  s.addText("Sample run",{x:8.8,y:2.0,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:SEA});
  s.addShape("rect",{x:8.8,y:2.5,w:3.65,h:1.65,fill:{color:"000000"}});
  s.addText("First: Juan\nLast: Cruz\nWelcome, Juan Cruz!",{x:9.0,y:2.6,w:3.4,h:1.5,fontFace:MONO,fontSize:12,color:"5AE68A",valign:"top"});
  card(s,8.5,4.45,4.25,1.75,CARD);
  s.addText("It's I-P-O again",{x:8.8,y:4.6,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:AMBER});
  s.addText(bullets(["Input: cin >> first, last","Process: join with +","Output: cout the greeting"],{fontSize:12.5}),{x:8.8,y:5.0,w:3.65,h:1.2,valign:"top"});
  s.addNotes("Live-code this together — it's the sign-up greeting the whole lesson built toward. Point out the I-P-O parts again. Uses cin >> (one word each) so it stays simple; a full-name version would use getline. Let students run it with their own names.");
}

/* ---------------- 17 — COMMON MISTAKES ---------------- */
{
  const s = slide();
  header(s, "Common Mistakes to Avoid");
  const rows=[["cin >> for a full name","Use getline for text with spaces"],["Forgot #include <string>","Add it at the top of the program"],["first + last  → \"JuanCruz\"","Add a space: first + \" \" + last"],["name[1] for the first letter","First letter is name[0]"]];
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
  s.addNotes("These four cover most string errors. The cin>>-vs-getline and the missing-space ones are the most common. Match a stuck student's code to a row and let them self-correct — the self-diagnosis habit again.");
}

/* ---------------- 18 — HANDS ON ---------------- */
{
  const s = slide();
  header(s, "Your Turn — Name Card");
  card(s,0.6,1.85,6.05,4.5,WHITE);
  s.addText("Task",{x:0.95,y:2.1,w:5,h:0.45,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  s.addText(bullets([
    "Ask for the user's first and last name.",
    "Join them into a full name.",
    "Greet them: \"Hello, <full name>!\"",
    "Show how many letters are in the full name.",
  ],{fontSize:14.5}),{x:0.95,y:2.55,w:5.4,h:3.2,valign:"top"});
  card(s,6.85,1.85,5.9,4.5,CARD);
  s.addText("Starter",{x:7.2,y:2.05,w:5,h:0.45,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  code(s,7.2,2.55,5.25,3.5,[
    {text:"string first, last;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << \"First: \";",options:{color:"E8F4F6",breakLine:true}},
    {text:"cin >> first;",options:{color:"F4C77B",breakLine:true}},
    {text:"// ask for last name too",options:{color:"6F9BB0",breakLine:true}},
    {text:"string full = first + \" \" + last;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << full.length();",options:{color:"E8F4F6",breakLine:false}},
  ]);
  s.addNotes("Hands-on in class; pair students without a PC. Watch for the missing space in concatenation and forgetting #include <string>. Fast finishers: try printing the first letter (full[0]) or reading the full name with getline instead. Volunteers share their name-card output.");
}

/* ---------------- 19 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Recap — What We Learned Today");
  const items=[
    ["String","Text stored in double quotes"],
    ["#include <string>","Needed to use strings"],
    ["cin >> vs getline","one word vs a whole line"],
    ["Concatenation","join text with +"],
    [".length()","count the characters"],
    ["== on strings","compare text (case-sensitive)"],
  ];
  const cols=2, cw=5.9, ch=1.3, x0=0.6, y0=1.75, gx=0.35, gy=0.28;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.28,cy+0.35,0.6,SEA,"✓");
    s.addText(it[0],{x:cx+1.05,y:cy+0.15,w:cw-1.2,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:INK});
    s.addText(it[1],{x:cx+1.05,y:cy+0.66,w:cw-1.2,h:0.55,fontFace:BODY,fontSize:12.5,color:MUTE});
  });
  s.addNotes("Recap by asking, not telling. Emphasize the two most useful takeaways: getline for full lines, and + for joining. Praise them — they can now handle text, the other half of data alongside numbers.");
}

/* ---------------- 20 — CHECKPOINT + REVIEW ---------------- */
{
  const s = slide();
  header(s, "Review & Think Deeper");
  card(s,0.6,1.6,12.15,1.15,CARD);
  badge(s,0.9,1.85,0.65,AMBER,"?",DARK);
  s.addText([
    {text:"Checkpoint:  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"Why does cin >> fail to read \"Juan Dela Cruz\" fully, and what should you use instead?",options:{color:INK,fontSize:16}},
  ],{x:1.75,y:1.6,w:10.7,h:1.15,fontFace:BODY,valign:"middle"});
  s.addText("Think deeper — discuss with a seatmate:",{x:0.7,y:2.95,w:11,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:MUTE});
  const qs=[
    "What is the difference between joining \"5\" + \"3\" and adding 5 + 3?",
    "Why does first + last give \"JuanCruz\"? How do you fix it?",
    "Would \"cebu\" == \"Cebu\" be true or false? Why?",
    "In \"Hello\", what character is at position 0? At position 1?",
    "Give a real app where a program needs getline instead of cin >> .",
  ];
  card(s,0.6,3.4,12.15,3.15,WHITE);
  s.addText(qs.map((q,i)=>({text:q,options:{bullet:{indent:20},breakLine:i!==qs.length-1,paraSpaceAfter:10,fontFace:BODY,fontSize:15,color:INK}})),
    {x:1.0,y:3.65,w:11.4,h:2.7,valign:"top"});
  s.addNotes("Checkpoint first (cin >> stops at the space → use getline). The five questions are think/pair/share. Q1 and Q3 catch the classic traps (join vs add, case-sensitivity). Q5 connects to real apps (chat messages, addresses). Reward reasoning.");
}

/* ---------------- 21 — PRELIM EXAM HEADS-UP ---------------- */
{
  const s = slide(true);
  s.addText("Next Week — Preliminary Examination",{x:0.8,y:1.2,w:11.7,h:0.9,fontFace:HEAD,fontSize:34,bold:true,color:WHITE});
  s.addText("Covers everything from Weeks 1–4. You've got this!",{x:0.82,y:2.2,w:11.7,h:0.5,fontFace:BODY,fontSize:18,italic:true,color:"CFE9EC"});
  card(s,0.8,2.95,5.85,3.3,"0C384A");
  s.addText("What to review",{x:1.1,y:3.15,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"Computers & the Input–Process–Output idea\n",options:{fontSize:14,color:"E8F4F6",breakLine:true,paraSpaceAfter:6}},
    {text:"C++ structure: #include, main(), cout, return 0\n",options:{fontSize:14,color:"E8F4F6",breakLine:true,paraSpaceAfter:6}},
    {text:"Variables, data types, constants, naming\n",options:{fontSize:14,color:"E8F4F6",breakLine:true,paraSpaceAfter:6}},
    {text:"cin/cout, operators, and strings",options:{fontSize:14,color:"E8F4F6"}},
  ],{x:1.1,y:3.6,w:5.3,h:2.5,fontFace:BODY,valign:"top"});
  card(s,6.95,2.95,5.55,3.3,"0C384A");
  s.addText("How to prepare",{x:7.25,y:3.15,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:SEA});
  s.addText([
    {text:"Re-read your notes and the recap slides\n",options:{fontSize:14,color:"E8F4F6",breakLine:true,paraSpaceAfter:6}},
    {text:"Practice tracing small programs by hand\n",options:{fontSize:14,color:"E8F4F6",breakLine:true,paraSpaceAfter:6}},
    {text:"Rest well and come with questions\n",options:{fontSize:14,color:"E8F4F6",breakLine:true,paraSpaceAfter:6}},
    {text:"Bring a review question — we'll warm up first",options:{fontSize:14,italic:true,color:"9FD9DD"}},
  ],{x:7.25,y:3.6,w:5.0,h:2.5,fontFace:BODY,valign:"top"});
  s.addNotes("Reassure the cohort — they tested low coming in, so exam anxiety is real. Emphasize that everything on the exam is what we practiced together. Tracing programs by hand needs no PC, which suits students without laptops. Offer a short review session at the start of the exam period. End warm and confident.");
}

p.writeFile({ fileName: "/sessions/magical-cool-shannon/mnt/outputs/Week04_Strings.pptx" }).then(f=>console.log("WROTE", f, "slides:", n));
