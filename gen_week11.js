const pptxgen = require("pptxgenjs");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "ITC 12";
p.title = "Computer Programming 1 - Week 11";

const DARK = "04293A", TEAL = "046E8F", SEA = "0F9D9D", AMBER = "F4A81D";
const INK = "1F3540", MUTE = "6A7C84", WHITE = "FFFFFF";
const CARD = "F2F8F9", LINEC = "D8E6EA", CODEBG = "062A3A", RED = "C0392B", REDBG = "FBEEEC", REDINK = "92392B", GREEN = "1E7B4F";
const HEAD = "Cambria", BODY = "Calibri", MONO = "Courier New";
const WK = "W11";

let n = 0;
function slide(dark) {
  n++;
  const s = p.addSlide();
  s.background = { color: dark ? DARK : WHITE };
  if (!dark) {
    s.addText("ITC 12 · Computer Programming 1 · Week 11", { x:0.5, y:7.08, w:8, h:0.3, fontFace:BODY, fontSize:9, color:MUTE });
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
  s.addText(title, { x:1.95, y:2.55, w:10.5, h:1.1, fontFace:HEAD, fontSize:38, bold:true, color:WHITE, valign:"middle" });
  if (sub) s.addText(sub, { x:1.97, y:3.7, w:10.5, h:0.6, fontFace:BODY, fontSize:16, italic:true, color:"9FD9DD" });
  return s;
}
function bullets(items, opts) {
  return items.map((t,i)=>({ text:t, options:Object.assign({ bullet:{indent:14}, breakLine:true, paraSpaceAfter:8, fontFace:BODY, fontSize:16, color:INK }, opts||{}, i===items.length-1?{breakLine:false}:{}) }));
}
// memory box: a labeled variable box with a name above and an address below
function memBox(s, x, y, w, value, name, addr, hl) {
  s.addShape("roundRect",{x,y,w,h:0.9,rectRadius:0.05,fill:{color:hl?SEA:WHITE},line:{color:hl?SEA:TEAL,width:hl?2:1.25}});
  s.addText(String(value),{x,y,w,h:0.9,align:"center",valign:"middle",fontFace:MONO,fontSize:18,bold:true,color:hl?WHITE:INK});
  if(name) s.addText(name,{x,y:y-0.42,w,h:0.4,align:"center",fontFace:BODY,fontSize:14,bold:true,color:INK});
  if(addr) s.addText(addr,{x,y:y+0.95,w,h:0.35,align:"center",fontFace:MONO,fontSize:12,color:AMBER});
}

/* ---------------- 1 — TITLE ---------------- */
{
  const s = slide(true);
  s.addText("COMPUTER PROGRAMMING 1", { x:0.8, y:1.5, w:11.7, h:0.6, fontFace:BODY, fontSize:18, color:SEA, charSpacing:3 });
  s.addText("Pointers and References", { x:0.8, y:2.05, w:11.7, h:1.3, fontFace:HEAD, fontSize:44, bold:true, color:WHITE });
  s.addText("Week 11 — Where data lives in memory, and how to reach it",
    { x:0.82, y:3.45, w:11.7, h:0.6, fontFace:BODY, fontSize:18, italic:true, color:"CFE9EC" });
  badge(s, 0.85, 4.65, 0.55, AMBER, "11", DARK);
  s.addText("Take it slow — this topic clicks with pictures, not memorizing.",
    { x:1.55, y:4.65, w:10.8, h:0.55, fontFace:BODY, fontSize:15, color:"9FD9DD", valign:"middle" });
  s.addText("Southland College · School of Engineering, Computer Studies and Architecture",
    { x:0.82, y:6.6, w:11.7, h:0.4, fontFace:BODY, fontSize:12, color:"7FB6BC" });
  s.addNotes("INSTRUCTOR NOTE (cohort): Pointers are famously hard, and this group is low-prep — so keep it VISUAL and conceptual, not syntax-heavy. Lean entirely on the house-address analogy from Week 9's primer. Goal (CLO 3) is to IDENTIFY what pointers/references are for, not master them. Reassure them repeatedly; confusion here is normal.");
}

/* ---------------- 2 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Last Meeting — Quick Recap");
  const items=[
    ["Array","many values, one name, same type"],
    ["Index","position number, starts at 0"],
    ["Array + loop","for i, use score[i]"],
    ["2D array","a grid: grid[row][col]"],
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
    {text:"Your house has an address so people can find it without carrying the house around. What if a variable had an address too?",options:{color:INK,fontSize:16}},
  ],{x:1.85,y:4.95,w:10.6,h:1.4,fontFace:BODY,valign:"middle"});
  s.addNotes("Quick recall of arrays. The house-address warm-up is the doorway into today: variables, like houses, sit at addresses in memory. A pointer is just a note with an address written on it.");
}

/* ---------------- 3 — OBJECTIVES ---------------- */
{
  const s = slide();
  header(s, "Today's Learning Objectives");
  card(s,0.6,1.7,7.7,4.9,WHITE);
  s.addText("By the end of this meeting, you will be able to:", {x:0.95,y:1.95,w:7,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  const objs=[
    "Explain that every variable has a memory address.",
    "Use the address-of operator (&) to get a variable's address.",
    "Explain what a pointer is and use the dereference operator (*) to reach its value.",
    "Explain what a reference (an alias) is.",
    "Identify when pointers and references are useful.",
  ];
  s.addText(bullets(objs,{fontSize:15,color:INK,paraSpaceAfter:11}), {x:0.95,y:2.5,w:7,h:3.9,valign:"top"});
  card(s,8.6,1.7,4.2,4.9,CARD);
  s.addText("Curriculum Alignment",{x:8.9,y:1.95,w:3.6,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  badge(s,8.9,2.55,0.7,AMBER,"CLO 3",DARK);
  s.addText([
    {text:"CLO 3\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Identify the purpose and appropriate use of C++ constructs for accessing and manipulating data.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:9.75,y:2.5,w:2.85,h:1.6,valign:"top",fontFace:BODY});
  s.addText([
    {text:"Week 11 ILO\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Identify the purpose and use of pointers and references in accessing and manipulating data.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:8.9,y:4.35,w:3.7,h:2.0,valign:"top",fontFace:BODY});
  s.addNotes("Note CLO 3 — 'Identify the purpose'. Set expectations: the goal is understanding WHAT these are and WHY they help, not writing complex pointer code. Objective 5 is the key. Keep the bar reachable.");
}

/* ---------------- 4 — DIVIDER: MEMORY ---------------- */
divider("Memory & Addresses", "01", "Every variable lives somewhere").addNotes(
  "Set the foundation: memory is like a huge street of numbered houses. Each variable lives in one.");

/* ---------------- 5 — MEMORY ---------------- */
{
  const s = slide();
  header(s, "Every Variable Has an Address");
  card(s,0.6,1.8,6.0,4.5,WHITE);
  s.addText("When you make a variable, the computer stores it somewhere in memory.",
    {x:0.95,y:2.1,w:5.3,h:1.2,fontFace:BODY,fontSize:18,color:INK,valign:"top"});
  s.addText("That location has an address — a number the computer uses to find the value.",
    {x:0.95,y:3.3,w:5.3,h:1.3,fontFace:BODY,fontSize:16,color:MUTE,valign:"top"});
  s.addText("You usually don't see it — but it's always there.",
    {x:0.95,y:4.7,w:5.3,h:0.9,fontFace:BODY,fontSize:15,italic:true,bold:true,color:TEAL,valign:"top"});
  card(s,6.95,1.8,5.8,4.5,CARD);
  s.addText("Analogy: houses on a street",{x:7.3,y:2.05,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText("Memory is a long street of numbered houses. Your variable is a house; its address is the house number. To find the value, the computer goes to that address.",
    {x:7.3,y:2.65,w:5.1,h:2.0,fontFace:BODY,fontSize:15,color:MUTE,valign:"top"});
  memBox(s, 7.9, 5.0, 1.8, 10, "age", "0x7ffe");
  s.addNotes("Foundation slide. Memory = a street of numbered houses; a variable = a house; the address = the house number. The value lives inside. Students never had to think about addresses before — reassure them it's been there all along, just hidden. Point at the age box and its address label.");
}

/* ---------------- 6 — & OPERATOR ---------------- */
{
  const s = slide();
  header(s, "The Address-of Operator  ( & )");
  code(s,0.6,1.9,7.4,2.4,[
    {text:"int age = 10;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << age;   ",options:{color:"E8F4F6"}},{text:"// 10  (the value)",options:{color:"6F9BB0",breakLine:true}},
    {text:"cout << &age;  ",options:{color:"E8F4F6"}},{text:"// 0x7ffe (the address)",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,7.95,1.9,4.8,2.4,CARD);
  s.addText("& — the address-of operator",{x:8.25,y:2.1,w:4.3,h:0.6,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText("Put & in front of a variable to get WHERE it lives, instead of what's inside it.",
    {x:8.25,y:2.55,w:4.3,h:1.6,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  s.addText("age  gives you the value (10).   &age  gives you the address (like 0x7ffe).",
    {x:0.6,y:4.7,w:12,h:0.5,fontFace:BODY,fontSize:16,italic:true,color:TEAL});
  s.addText("The exact address looks different every run — that's normal.",
    {x:0.6,y:5.35,w:12,h:0.5,fontFace:BODY,fontSize:14,color:MUTE});
  s.addNotes("& = 'address of'. age is the value; &age is the house number. Demo it live — the address prints as a hex number and changes each run, which is fine. Don't dwell on hex; the point is 'this is WHERE the variable lives'. This & is the same symbol as references later, but here it means 'address of'.");
}

/* ---------------- 7 — DIVIDER: POINTERS ---------------- */
divider("Pointers", "02", "A variable that stores an address").addNotes(
  "A pointer is just a variable that holds an address — a note with a house number written on it.");

/* ---------------- 8 — WHAT IS A POINTER ---------------- */
{
  const s = slide();
  header(s, "What is a Pointer?");
  card(s,0.6,1.8,6.0,4.5,WHITE);
  s.addText("A pointer is a variable that stores the address of another variable.",
    {x:0.95,y:2.1,w:5.3,h:1.3,fontFace:BODY,fontSize:19,color:INK,valign:"top"});
  s.addText("Instead of holding a value like 10, it holds WHERE a value lives.",
    {x:0.95,y:3.4,w:5.3,h:1.3,fontFace:BODY,fontSize:16,color:MUTE,valign:"top"});
  card(s,6.95,1.8,5.8,4.5,CARD);
  s.addText("Analogy: a note with an address",{x:7.3,y:2.05,w:5.2,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText("You don't carry your friend's house with you — you carry a note with their address. A pointer is that note: it doesn't hold the value, it holds directions to it.",
    {x:7.3,y:2.65,w:5.1,h:2.2,fontFace:BODY,fontSize:15,color:MUTE,valign:"top"});
  // diagram
  memBox(s, 1.3, 5.35, 1.6, "0x7ffe", "p (pointer)");
  s.addText("→",{x:3.0,y:5.35,w:0.8,h:0.9,fontFace:BODY,fontSize:30,bold:true,color:AMBER,align:"center",valign:"middle"});
  memBox(s, 3.9, 5.35, 1.6, 10, "age", "0x7ffe");
  s.addNotes("A pointer = a note with an address on it. It doesn't hold 10; it holds directions to where 10 lives. Point at the diagram: p holds age's address, so p 'points to' age. This is the whole idea — everything else is just syntax for making and following that note.");
}

/* ---------------- 9 — DECLARING POINTER ---------------- */
{
  const s = slide();
  header(s, "Making a Pointer");
  code(s,0.6,1.9,7.4,2.2,[
    {text:"int age = 10;",options:{color:"F4C77B",breakLine:true}},
    {text:"int* p = &age;   ",options:{color:"F4C77B"}},{text:"// p holds age's address",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,7.95,1.9,4.8,2.2,CARD);
  s.addText("Reading it",{x:8.25,y:2.1,w:4.3,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"int*",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:14}},
    {text:"  a pointer to an int\n",options:{fontSize:13.5,color:MUTE,breakLine:true}},
    {text:"&age",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:14}},
    {text:"  the address of age",options:{fontSize:13.5,color:MUTE}},
  ],{x:8.25,y:2.5,w:4.3,h:1.5,fontFace:BODY,valign:"top"});
  s.addText("The  *  in the declaration says \"this is a pointer.\"  We fill it with an address using &.",
    {x:0.6,y:4.4,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  memBox(s, 1.3, 5.35, 1.6, "0x7ffe", "p");
  s.addText("points to →",{x:3.0,y:5.35,w:1.5,h:0.9,fontFace:BODY,fontSize:13,bold:true,color:AMBER,align:"center",valign:"middle"});
  memBox(s, 4.6, 5.35, 1.6, 10, "age");
  s.addNotes("int* p means 'p is a pointer to an int'. We set it with &age (age's address). Now p points to age. The * here is part of the TYPE (declaring a pointer) — a different job from the * on the next slide. Flag that now to prevent confusion.");
}

/* ---------------- 10 — DEREFERENCE ---------------- */
{
  const s = slide();
  header(s, "The Dereference Operator  ( * )");
  code(s,0.6,1.9,7.4,2.8,[
    {text:"int age = 10;",options:{color:"F4C77B",breakLine:true}},
    {text:"int* p = &age;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << *p;   ",options:{color:"E8F4F6"}},{text:"// 10  (the value at p)",options:{color:"6F9BB0",breakLine:true}},
    {text:"*p = 20;      ",options:{color:"F4C77B"}},{text:"// changes age to 20!",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,7.95,1.9,4.8,2.8,CARD);
  s.addText("* — the dereference operator",{x:8.25,y:2.1,w:4.3,h:0.6,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText("Putting * before a pointer follows the address to the actual value. This is called dereferencing.",
    {x:8.25,y:2.75,w:4.3,h:1.5,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  s.addText("Because p points to age,  *p = 20  reaches through the pointer and changes age itself.",
    {x:0.6,y:5.0,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addText("Follow the note to the house, then change what's inside.",
    {x:0.6,y:5.6,w:12,h:0.5,fontFace:BODY,fontSize:14,color:MUTE});
  s.addNotes("* (dereference) = 'go to the address and use what's there'. *p reads 10; *p = 20 walks to age's house and changes its contents to 20. THE key power: through a pointer you can change the original variable. Analogy: the note leads you to the house, and you rearrange the furniture inside. Go slow — this is the hardest idea today.");
}

/* ---------------- 11 — RECAP & vs * ---------------- */
{
  const s = slide();
  header(s, "Two Symbols, Don't Mix Them Up");
  card(s,0.6,1.95,6.0,4.1,WHITE);
  s.addText("&  — address-of operator",{x:0.95,y:2.2,w:5.5,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:TEAL});
  s.addText("Gets WHERE a variable lives.",{x:0.95,y:2.8,w:5.1,h:0.5,fontFace:BODY,fontSize:15,color:MUTE});
  code(s,0.95,3.35,5.1,0.8,[{text:"p = &age;",options:{color:"F4C77B"}}]);
  s.addText("\"Give me age's address.\"",{x:0.95,y:4.3,w:5.1,h:0.5,fontFace:BODY,fontSize:14,italic:true,color:INK});
  card(s,6.95,1.95,5.8,4.1,CARD);
  s.addText("*  — dereference operator",{x:7.3,y:2.2,w:5.5,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:AMBER});
  s.addText("Follows a pointer to the value.",{x:7.3,y:2.8,w:5.1,h:0.5,fontFace:BODY,fontSize:15,color:MUTE});
  code(s,7.3,3.35,5.1,0.8,[{text:"cout << *p;",options:{color:"F4C77B"}}]);
  s.addText("\"Go to that address, show the value.\"",{x:7.3,y:4.3,w:5.1,h:0.5,fontFace:BODY,fontSize:14,italic:true,color:INK});
  s.addText("& takes an address.  * follows an address.  They're opposites.",
    {x:0.6,y:5.4,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,bold:true,color:TEAL,align:"center"});
  s.addNotes("Clear the biggest confusion: & takes an address (value → address); * follows an address (address → value). They're opposites. Chant it: 'ampersand gets the address, star goes to the value.' Note * also appears in the declaration (int*) meaning 'pointer type' — same symbol, context tells you which.");
}

/* ---------------- 12 — DIVIDER: REFERENCES ---------------- */
divider("References", "03", "A nickname for an existing variable").addNotes(
  "References are the friendlier cousin of pointers — an alias, a second name for the same variable. No addresses to think about.");

/* ---------------- 13 — WHAT IS A REFERENCE ---------------- */
{
  const s = slide();
  header(s, "What is a Reference?");
  code(s,0.6,1.9,7.4,2.4,[
    {text:"int age = 10;",options:{color:"F4C77B",breakLine:true}},
    {text:"int& ref = age;  ",options:{color:"F4C77B"}},{text:"// ref is another name",options:{color:"6F9BB0",breakLine:true}},
    {text:"ref = 20;        ",options:{color:"F4C77B"}},{text:"// age is now 20",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,7.95,1.9,4.8,2.4,CARD);
  s.addText("An alias (nickname)",{x:8.25,y:2.1,w:4.3,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText("ref is not a copy — it's a second NAME for age. Change one, the other changes too.",
    {x:8.25,y:2.55,w:4.3,h:1.6,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  s.addText("Analogy: a nickname. \"Toto\" and \"Roberto\" are the same person — call either name, same guy.",
    {x:0.6,y:4.7,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addText("int&  means \"a reference to an int.\"  Set it once, and it sticks to that variable.",
    {x:0.6,y:5.35,w:12,h:0.5,fontFace:BODY,fontSize:14,color:MUTE});
  s.addNotes("A reference = a nickname. ref and age are the SAME box with two names. No addresses, no *. Analogy: 'Toto' and 'Roberto' — different names, same person. Simpler than pointers, which is why references are often preferred. Note: a reference must be set when created and can't switch to another variable.");
}

/* ---------------- 14 — POINTERS vs REFERENCES ---------------- */
{
  const s = slide();
  header(s, "Pointers vs References");
  // header row
  s.addText("",{x:0.6,y:1.85,w:3.0,h:0.5});
  s.addShape("rect",{x:3.6,y:1.85,w:4.5,h:0.55,fill:{color:TEAL}});
  s.addText("Pointer",{x:3.6,y:1.85,w:4.5,h:0.55,align:"center",valign:"middle",fontFace:BODY,fontSize:15,bold:true,color:WHITE});
  s.addShape("rect",{x:8.1,y:1.85,w:4.65,h:0.55,fill:{color:AMBER}});
  s.addText("Reference",{x:8.1,y:1.85,w:4.65,h:0.55,align:"center",valign:"middle",fontFace:BODY,fontSize:15,bold:true,color:DARK});
  const rows=[
    ["What it is","holds an address","another name (alias)"],
    ["Symbol","int* p = &x;","int& r = x;"],
    ["To reach value","use *p","just use r"],
    ["Can be empty?","yes (can be null)","no — must bind to a variable"],
  ];
  rows.forEach((r,i)=>{
    const cy=2.5+i*0.95;
    card(s,0.6,cy,3.0,0.82,CARD);
    s.addText(r[0],{x:0.8,y:cy,w:2.7,h:0.82,fontFace:BODY,fontSize:13.5,bold:true,color:INK,valign:"middle"});
    card(s,3.7,cy,4.3,0.82,WHITE);
    s.addText(r[1],{x:3.9,y:cy,w:4.0,h:0.82,fontFace:i===1?MONO:BODY,fontSize:13.5,color:INK,valign:"middle"});
    card(s,8.2,cy,4.45,0.82,WHITE);
    s.addText(r[2],{x:8.4,y:cy,w:4.1,h:0.82,fontFace:i===1?MONO:BODY,fontSize:13.5,color:INK,valign:"middle"});
  });
  s.addText("Both let you reach and change another variable. References are simpler; pointers are more flexible.",
    {x:0.6,y:6.4,w:12,h:0.4,fontFace:BODY,fontSize:14,italic:true,color:TEAL,align:"center"});
  s.addNotes("Side-by-side so students see they solve the same problem two ways. Bottom line: references are easier to read (no * needed); pointers are more flexible (can be null, can be reassigned). For beginners, references are usually the friendlier choice. Don't require memorizing the table — recognition is enough.");
}

/* ---------------- 15 — DIVIDER: WHY ---------------- */
divider("Why They Matter", "04", "Letting a function change the original").addNotes(
  "The big practical payoff: passing by reference lets a function change the caller's variable — connect to functions from Week 7.");

/* ---------------- 16 — PASS BY VALUE vs REF ---------------- */
{
  const s = slide();
  header(s, "Pass by Value vs Pass by Reference");
  card(s,0.6,1.9,6.0,4.3,REDBG);
  s.addText("By value — works on a COPY",{x:0.95,y:2.1,w:5,h:0.4,fontFace:BODY,fontSize:14.5,bold:true,color:RED});
  code(s,0.95,2.55,5.1,1.7,[
    {text:"void addOne(int n) {",options:{color:"F6A5A0",breakLine:true}},
    {text:"    n++;",options:{color:"F6A5A0",breakLine:true}},
    {text:"}",options:{color:"F6A5A0",breakLine:true}},
    {text:"// original is unchanged",options:{color:"F6A5A0",breakLine:false}},
  ]);
  s.addText("The function gets a copy; the caller's variable stays the same.",
    {x:0.95,y:4.4,w:5.1,h:1.0,fontFace:BODY,fontSize:13.5,color:REDINK,valign:"top"});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("By reference — works on the ORIGINAL",{x:7.3,y:2.1,w:5.3,h:0.4,fontFace:BODY,fontSize:14.5,bold:true,color:GREEN});
  code(s,7.3,2.55,5.1,1.7,[
    {text:"void addOne(int& n) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    n++;",options:{color:"F4C77B",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:true}},
    {text:"// original DOES change",options:{color:"9FE0B0",breakLine:false}},
  ]);
  s.addText("The & makes n an alias for the caller's variable, so the change sticks.",
    {x:7.3,y:4.4,w:5.1,h:1.0,fontFace:BODY,fontSize:13.5,color:MUTE,valign:"top"});
  s.addNotes("THE reason references matter, tied to Week 7 functions. By value: the function edits a photocopy — the original is untouched. By reference (int& n): the function edits the real thing. Just one character (&) changes everything. This is the 'why' behind the whole lesson — spend time here.");
}

/* ---------------- 17 — SWAP ---------------- */
{
  const s = slide();
  header(s, "Classic Example: Swapping Two Values");
  code(s,0.6,1.9,7.4,3.2,[
    {text:"void swap(int& a, int& b) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    int temp = a;",options:{color:"F4C77B",breakLine:true}},
    {text:"    a = b;",options:{color:"F4C77B",breakLine:true}},
    {text:"    b = temp;",options:{color:"F4C77B",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:true}},
    {text:"swap(x, y);  ",options:{color:"E8F4F6"}},{text:"// x and y really trade",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,7.95,1.9,4.8,3.2,CARD);
  s.addText("Why references shine",{x:8.25,y:2.1,w:4.3,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText("To truly swap x and y, the function must touch the ORIGINALS. With int& a, int& b, it does. temp just holds one value while they trade places.",
    {x:8.25,y:2.55,w:4.3,h:2.4,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  s.addText("Without references, swap would only shuffle copies — the real x and y wouldn't change.",
    {x:0.6,y:5.35,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("The textbook use of references. Swapping needs to change the real x and y, so we pass by reference. temp is a holding cup so nothing is lost mid-swap. Trace it with x=5, y=8: temp=5, a becomes 8, b becomes 5. Without &, it wouldn't work — a great demonstration of why the concept matters.");
}

/* ---------------- 18 — COMMON MISTAKES ---------------- */
{
  const s = slide();
  header(s, "Common Mistakes to Avoid");
  const rows=[["Mixing up & and *","& takes address · * follows it"],["Reading *p before p points anywhere","Point it at a variable first"],["Expecting a by-value change to stick","Use int& to change the original"],["Forgetting * to reach the value","Use *p, not p, for the value"]];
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
  s.addNotes("The & / * mix-up is by far the most common. Keep pointing them at variables before dereferencing. The 'by-value doesn't stick' one connects to the previous slides. Match a stuck student's bug to a row.");
}

/* ---------------- 19 — PREDICT ---------------- */
{
  const s = slide();
  header(s, "Predict the Output");
  s.addText("Trace each by hand. What is printed?",{x:0.6,y:1.6,w:12,h:0.4,fontFace:BODY,fontSize:15,color:INK});
  code(s,0.6,2.15,5.9,2.6,[
    {text:"int x = 5;",options:{color:"F4C77B",breakLine:true}},
    {text:"int* p = &x;",options:{color:"F4C77B",breakLine:true}},
    {text:"*p = 9;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << x;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  code(s,6.85,2.15,5.9,2.6,[
    {text:"int x = 5;",options:{color:"F4C77B",breakLine:true}},
    {text:"int& r = x;",options:{color:"F4C77B",breakLine:true}},
    {text:"r = r + 3;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << x;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,0.6,4.9,5.9,0.95,CARD);
  s.addText([{text:"Answer:  ",options:{bold:true,color:TEAL,fontSize:15}},{text:"9   (*p changed x)",options:{color:INK,fontSize:15}}],{x:0.9,y:4.9,w:5.4,h:0.95,valign:"middle",fontFace:BODY});
  card(s,6.85,4.9,5.9,0.95,CARD);
  s.addText([{text:"Answer:  ",options:{bold:true,color:TEAL,fontSize:15}},{text:"8   (r is x, so x becomes 8)",options:{color:INK,fontSize:15}}],{x:7.15,y:4.9,w:5.4,h:0.95,valign:"middle",fontFace:BODY});
  s.addNotes("Cover answers first. Left: *p = 9 reaches through the pointer and changes x to 9. Right: r is an alias for x, so r = r+3 makes x = 8. Both show the same theme — pointers and references reach the ORIGINAL. Reveal after they commit.");
}

/* ---------------- 20 — HANDS ON ---------------- */
{
  const s = slide();
  header(s, "Your Turn — Reach and Change");
  card(s,0.6,1.85,6.05,4.5,WHITE);
  s.addText("Task",{x:0.95,y:2.1,w:5,h:0.45,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  s.addText(bullets([
    "Make an int  x = 7;",
    "Make a pointer  p  to x, print  *p.",
    "Use  *p  to change x to 15, print x.",
    "Write a doubleIt(int& n) that doubles n.",
  ],{fontSize:14.5}),{x:0.95,y:2.55,w:5.4,h:3.2,valign:"top"});
  card(s,6.85,1.85,5.9,4.5,CARD);
  s.addText("Starter",{x:7.2,y:2.05,w:5,h:0.45,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  code(s,7.2,2.55,5.25,3.5,[
    {text:"int x = 7;",options:{color:"F4C77B",breakLine:true}},
    {text:"int* p = &x;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << *p << endl;",options:{color:"E8F4F6",breakLine:true}},
    {text:"*p = 15;",options:{color:"F4C77B",breakLine:true}},
    {text:"// void doubleIt(int& n)...",options:{color:"6F9BB0",breakLine:false}},
  ]);
  s.addNotes("Hands-on in class; pair students without a PC. Expect & / * mix-ups — that's the learning. Have them print x before and after *p = 15 to SEE the original change. Fast finishers: write swap and prove x and y trade. Keep it low-pressure; understanding beats speed today.");
}

/* ---------------- 21 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Recap — What We Learned Today");
  const items=[
    ["Address","where a variable lives in memory"],
    ["& (address-of)","gets the address of a variable"],
    ["Pointer","a variable that stores an address"],
    ["* (dereference)","follow a pointer to its value"],
    ["Reference","an alias — a second name"],
    ["Why","let a function change the original"],
  ];
  const cols=2, cw=5.9, ch=1.3, x0=0.6, y0=1.75, gx=0.35, gy=0.28;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.28,cy+0.35,0.6,SEA,"✓");
    s.addText(it[0],{x:cx+1.05,y:cy+0.15,w:cw-1.2,h:0.5,fontFace:MONO,fontSize:15,bold:true,color:INK});
    s.addText(it[1],{x:cx+1.05,y:cy+0.66,w:cw-1.2,h:0.55,fontFace:BODY,fontSize:12.5,color:MUTE});
  });
  s.addNotes("Recap by asking. Keep it visual — point back to the note-and-house analogy. The one takeaway if nothing else: pointers and references both let you reach and change the ORIGINAL variable. Reassure them this topic gets clearer with practice.");
}

/* ---------------- 22 — CHECKPOINT + REVIEW ---------------- */
{
  const s = slide();
  header(s, "Review & Think Deeper");
  card(s,0.6,1.6,12.15,1.15,CARD);
  badge(s,0.9,1.85,0.65,AMBER,"?",DARK);
  s.addText([
    {text:"Checkpoint:  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"What does & do, and what does * do? How are they opposites?",options:{color:INK,fontSize:16}},
  ],{x:1.75,y:1.6,w:10.7,h:1.15,fontFace:BODY,valign:"middle"});
  s.addText("Think deeper — discuss with a seatmate:",{x:0.7,y:2.95,w:11,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:MUTE});
  const qs=[
    "In the house analogy, what is the address, the house, and the note?",
    "How is a reference different from a normal copy of a variable?",
    "Why can a by-reference function change the original but a by-value one can't?",
    "If p points to x, what does *p = 0 do to x?",
    "Would you use pass-by-reference for a function that must update the caller's value? Why?",
  ];
  card(s,0.6,3.4,12.15,3.15,WHITE);
  s.addText(qs.map((q,i)=>({text:q,options:{bullet:{indent:20},breakLine:i!==qs.length-1,paraSpaceAfter:10,fontFace:BODY,fontSize:15,color:INK}})),
    {x:1.0,y:3.65,w:11.4,h:2.7,valign:"top"});
  s.addNotes("Checkpoint first (& takes an address, * follows one — opposites). Questions are think/pair/share. Q1 keeps the analogy alive; Q3 and Q5 target the CLO 3 'purpose' — WHEN and WHY to use references. Accept plain-English reasoning; this topic is about understanding, not syntax perfection.");
}

/* ---------------- 23 — NEXT WEEK PRIMER ---------------- */
{
  const s = slide(true);
  s.addText("See You Next Week!",{x:0.8,y:1.4,w:11.7,h:0.9,fontFace:HEAD,fontSize:40,bold:true,color:WHITE});
  s.addText("Week 12 — Struct and Enum",{x:0.82,y:2.5,w:11.7,h:0.6,fontFace:BODY,fontSize:22,color:SEA});
  s.addText("We'll group related data of DIFFERENT types under one name.",
    {x:0.82,y:3.2,w:11.5,h:0.6,fontFace:BODY,fontSize:16,italic:true,color:"CFE9EC"});
  card(s,0.8,4.2,11.7,2.1,"0C384A");
  s.addText("Think about this before next week:",{x:1.1,y:4.4,w:11,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"A student record has a name (text), an age (number), and a grade (decimal) — all belonging to ONE student.\n",options:{fontSize:15,color:"E8F4F6",breakLine:true,paraSpaceAfter:8}},
    {text:"An array can't mix types. What if one variable could bundle a name, age, and grade together?",options:{fontSize:15,italic:true,color:"9FD9DD"}},
  ],{x:1.1,y:4.85,w:11.2,h:1.3,fontFace:BODY,valign:"top"});
  s.addNotes("End on curiosity, no home coding. The student-record scenario previews struct: bundling different types (string, int, double) under one name — something arrays (same-type only) can't do. Connects to the 'related data' theme. Leave them feeling capable after a hard week.");
}

p.writeFile({ fileName: "/sessions/magical-cool-shannon/mnt/outputs/Week11_Pointers_and_References.pptx" }).then(f=>console.log("WROTE", f, "slides:", n));
