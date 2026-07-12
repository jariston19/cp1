const pptxgen = require("pptxgenjs");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "ITC 12";
p.title = "Computer Programming 1 - Week 12";

const DARK = "04293A", TEAL = "046E8F", SEA = "0F9D9D", AMBER = "F4A81D";
const INK = "1F3540", MUTE = "6A7C84", WHITE = "FFFFFF";
const CARD = "F2F8F9", LINEC = "D8E6EA", CODEBG = "062A3A", RED = "C0392B", REDBG = "FBEEEC", REDINK = "92392B", GREEN = "1E7B4F";
const HEAD = "Cambria", BODY = "Calibri", MONO = "Courier New";
const WK = "W12";

let n = 0;
function slide(dark) {
  n++;
  const s = p.addSlide();
  s.background = { color: dark ? DARK : WHITE };
  if (!dark) {
    s.addText("ITC 12 · Computer Programming 1 · Week 12", { x:0.5, y:7.08, w:8, h:0.3, fontFace:BODY, fontSize:9, color:MUTE });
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
// a struct-record visual: title box + field rows
function recordBox(s, x, y, w, title, fields) {
  s.addShape("roundRect",{x,y,w,h:0.55,rectRadius:0.05,fill:{color:TEAL}});
  s.addText(title,{x,y,w,h:0.55,align:"center",valign:"middle",fontFace:BODY,fontSize:15,bold:true,color:WHITE});
  fields.forEach((f,i)=>{
    const ry=y+0.55+i*0.62;
    s.addShape("rect",{x,y:ry,w,h:0.62,fill:{color:i%2?WHITE:CARD},line:{color:LINEC,width:0.75}});
    s.addText(f[0],{x:x+0.2,y:ry,w:w*0.5,h:0.62,fontFace:MONO,fontSize:13,bold:true,color:INK,valign:"middle"});
    s.addText(f[1],{x:x+w*0.5,y:ry,w:w*0.5-0.2,h:0.62,fontFace:MONO,fontSize:13,color:MUTE,valign:"middle",align:"right"});
  });
}

/* ---------------- 1 — TITLE ---------------- */
{
  const s = slide(true);
  s.addText("COMPUTER PROGRAMMING 1", { x:0.8, y:1.5, w:11.7, h:0.6, fontFace:BODY, fontSize:18, color:SEA, charSpacing:3 });
  s.addText("Struct and Enum", { x:0.8, y:2.05, w:11.7, h:1.3, fontFace:HEAD, fontSize:48, bold:true, color:WHITE });
  s.addText("Week 12 — Organizing your own kinds of data",
    { x:0.82, y:3.45, w:11.7, h:0.6, fontFace:BODY, fontSize:18, italic:true, color:"CFE9EC" });
  badge(s, 0.85, 4.65, 0.55, AMBER, "12", DARK);
  s.addText("Bundle related details together, and give names to your choices.",
    { x:1.55, y:4.65, w:10.8, h:0.55, fontFace:BODY, fontSize:15, color:"9FD9DD", valign:"middle" });
  s.addText("Southland College · School of Engineering, Computer Studies and Architecture",
    { x:0.82, y:6.6, w:11.7, h:0.4, fontFace:BODY, fontSize:12, color:"7FB6BC" });
  s.addNotes("INSTRUCTOR NOTE (cohort): This week is about ORGANIZING data (CLO 3 — identify when to use each). Structs are friendly and visual — lean on the 'record card' image. Open with the student-record scenario from last week: name (text), age (number), grade (decimal) all belong to one student, and an array can't mix types.");
}

/* ---------------- 2 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Last Meeting — Quick Recap");
  const items=[
    ["Address","where a variable lives in memory"],
    ["& / *","address-of and dereference operators"],
    ["Pointer","a variable that holds an address"],
    ["Reference","an alias — a second name"],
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
    {text:"A student has a name (text), age (number), and grade (decimal). An array holds only ONE type — so how do we keep them together?",options:{color:INK,fontSize:16}},
  ],{x:1.85,y:4.95,w:10.6,h:1.4,fontFace:BODY,valign:"middle"});
  s.addNotes("Light recall of pointers. The student-record warm-up motivates structs: arrays force one type, but a real 'thing' has attributes of different types. A struct bundles them under one name.");
}

/* ---------------- 3 — OBJECTIVES ---------------- */
{
  const s = slide();
  header(s, "Today's Learning Objectives");
  card(s,0.6,1.7,7.7,4.9,WHITE);
  s.addText("By the end of this meeting, you will be able to:", {x:0.95,y:1.95,w:7,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  const objs=[
    "Explain what a struct is and why programs use them.",
    "Define a struct and access its members with the dot ( . ).",
    "Store several records in an array of structs.",
    "Explain what an enum is and when to use it.",
    "Identify when a struct or enum best organizes the data.",
  ];
  s.addText(bullets(objs,{fontSize:15,color:INK,paraSpaceAfter:11}), {x:0.95,y:2.5,w:7,h:3.9,valign:"top"});
  card(s,8.6,1.7,4.2,4.9,CARD);
  s.addText("Curriculum Alignment",{x:8.9,y:1.95,w:3.6,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  badge(s,8.9,2.55,0.7,AMBER,"CLO 3",DARK);
  s.addText([
    {text:"CLO 3\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Identify the appropriate C++ constructs to organize and represent data for a problem.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:9.75,y:2.5,w:2.85,h:1.6,valign:"top",fontFace:BODY});
  s.addText([
    {text:"Week 12 ILO\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Identify the use of structures and enumerations in organizing user-defined data.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:8.9,y:4.35,w:3.7,h:2.0,valign:"top",fontFace:BODY});
  s.addNotes("Note CLO 3 — 'Identify'. Objective 5 is the goal: recognizing which construct fits. Structs group related different-type data; enums name a fixed set of choices. Keep the focus on organizing data cleanly.");
}

/* ---------------- 4 — THE PROBLEM ---------------- */
{
  const s = slide();
  header(s, "The Problem: Details That Belong Together");
  card(s,0.6,1.85,6.5,4.4,REDBG);
  s.addText("Loose, separate variables",{x:0.95,y:2.1,w:5.5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:RED});
  code(s,0.95,2.55,5.9,2.4,[
    {text:"string name1; int age1;",options:{color:"F6A5A0",breakLine:true}},
    {text:"double grade1;",options:{color:"F6A5A0",breakLine:true}},
    {text:"string name2; int age2;",options:{color:"F6A5A0",breakLine:true}},
    {text:"// ...gets messy fast",options:{color:"F6A5A0",breakLine:false}},
  ]);
  s.addText("Nothing ties name1, age1, grade1 together — they just happen to share a number.",
    {x:0.95,y:5.15,w:5.9,h:0.9,fontFace:BODY,fontSize:13.5,color:REDINK,valign:"top"});
  card(s,7.35,1.85,5.4,4.4,CARD);
  s.addText("The idea",{x:7.65,y:2.1,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:TEAL});
  s.addText("What if ONE variable could hold a name, an age, AND a grade together — as a single \"student\"?",
    {x:7.65,y:2.6,w:4.8,h:1.6,fontFace:BODY,fontSize:16,color:INK,valign:"top"});
  s.addText("That bundle is a struct.",{x:7.65,y:4.3,w:4.8,h:0.6,fontFace:BODY,fontSize:18,bold:true,italic:true,color:AMBER});
  s.addNotes("Show the mess: separate variables tied together only by a number in the name. Fragile and unreadable. A struct bundles the related fields into one 'student' value — the data now travels together. That's the motivation.");
}

/* ---------------- 5 — DIVIDER: STRUCT ---------------- */
divider("Structures (struct)", "01", "Bundle related fields under one name").addNotes(
  "A struct is like an ID card or a form: one card, several labeled fields (name, age, grade).");

/* ---------------- 6 — WHAT IS A STRUCT ---------------- */
{
  const s = slide();
  header(s, "What is a Struct?");
  card(s,0.6,1.8,6.0,4.5,WHITE);
  s.addText("A struct groups related values — even of different types — into one unit you name yourself.",
    {x:0.95,y:2.1,w:5.3,h:1.5,fontFace:BODY,fontSize:19,color:INK,valign:"top"});
  s.addText("Each value inside is a member (or field), like name, age, and grade.",
    {x:0.95,y:3.7,w:5.3,h:1.3,fontFace:BODY,fontSize:16,color:MUTE,valign:"top"});
  s.addText("Arrays: many of the SAME type.  Struct: a few RELATED, different types.",
    {x:0.95,y:5.15,w:5.3,h:0.9,fontFace:BODY,fontSize:14,italic:true,bold:true,color:TEAL,valign:"top"});
  s.addText("Analogy: an ID card",{x:7.3,y:1.95,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  recordBox(s, 7.5, 2.55, 4.9, "Student", [["name","\"Juan\""],["age","18"],["grade","90.5"]]);
  s.addNotes("A struct is a form or ID card: one card, several labeled fields of different types. Contrast with arrays (many of the same type). 'Member' or 'field' = one value inside. Point at the card visual — that's the mental model all lesson.");
}

/* ---------------- 7 — DEFINING ---------------- */
{
  const s = slide();
  header(s, "Defining a Struct");
  code(s,0.6,1.9,6.6,2.6,[
    {text:"struct Student {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    string name;",options:{color:"F4C77B",breakLine:true}},
    {text:"    int age;",options:{color:"F4C77B",breakLine:true}},
    {text:"    double grade;",options:{color:"F4C77B",breakLine:true}},
    {text:"};   ",options:{color:"E8F4F6"}},{text:"// don't forget this ;",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,7.35,1.9,5.4,2.6,CARD);
  s.addText("A blueprint",{x:7.65,y:2.1,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText("This defines a NEW type called Student. It doesn't make a student yet — it's the template for what every student has.",
    {x:7.65,y:2.55,w:4.8,h:1.8,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  card(s,0.6,4.9,12.15,1.0,REDBG);
  s.addText([
    {text:"Watch the semicolon:  ",options:{bold:true,color:RED,fontSize:15}},
    {text:"a struct definition ends with  };  — forgetting it is the most common struct error.",options:{color:REDINK,fontSize:15}},
  ],{x:1.0,y:4.9,w:11.4,h:1.0,fontFace:BODY,valign:"middle"});
  s.addNotes("Defining a struct creates a NEW TYPE (a blueprint) — no student exists yet, just the template. Put the definition above main(), like a function. Hammer the closing semicolon after the } — its absence causes confusing errors. Members are listed like normal variable declarations.");
}

/* ---------------- 8 — USING / DOT ---------------- */
{
  const s = slide();
  header(s, "Using a Struct — the Dot ( . )");
  code(s,0.6,1.9,6.8,3.0,[
    {text:"Student s;",options:{color:"F4C77B",breakLine:true}},
    {text:"s.name = \"Juan\";",options:{color:"F4C77B",breakLine:true}},
    {text:"s.age = 18;",options:{color:"F4C77B",breakLine:true}},
    {text:"s.grade = 90.5;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << s.name << \" is \" << s.age;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,7.55,1.9,5.2,3.0,CARD);
  s.addText("The dot reaches a member",{x:7.85,y:2.1,w:4.7,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"s.name",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:14}},
    {text:"  =  \"the name field of s\"\n\n",options:{fontSize:13.5,color:MUTE,breakLine:true}},
    {text:"Make a Student named s, then fill and read each field with a dot.",options:{fontSize:14,color:INK}},
  ],{x:7.85,y:2.55,w:4.7,h:2.2,fontFace:BODY,valign:"top"});
  s.addText("s.name means \"go into s, and use its name field.\"  One student, many labeled fields.",
    {x:0.6,y:5.1,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("Student s; makes one actual student from the blueprint. The DOT operator reaches a field: s.name, s.age, s.grade. Read s.name as 'the name of s'. Live-code filling and printing the fields. The dot is the whole access mechanism — simple and central.");
}

/* ---------------- 9 — WORKED EXAMPLE ---------------- */
{
  const s = slide();
  header(s, "Putting It Together");
  code(s,0.6,1.8,7.7,4.4,[
    {text:"struct Student {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    string name;",options:{color:"F4C77B",breakLine:true}},
    {text:"    int age;",options:{color:"F4C77B",breakLine:true}},
    {text:"};",options:{color:"E8F4F6",breakLine:true}},
    {text:"int main() {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    Student s;",options:{color:"F4C77B",breakLine:true}},
    {text:"    s.name = \"Ana\";  s.age = 17;",options:{color:"F4C77B",breakLine:true}},
    {text:"    cout << s.name << \", \" << s.age;",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.5,1.8,4.25,2.0,DARK);
  s.addText("Output",{x:8.8,y:2.0,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:SEA});
  s.addShape("rect",{x:8.8,y:2.5,w:3.65,h:1.2,fill:{color:"000000"}});
  s.addText("Ana, 17",{x:9.0,y:2.65,w:3.4,h:0.9,fontFace:MONO,fontSize:15,color:"5AE68A",valign:"top"});
  card(s,8.5,4.05,4.25,2.15,CARD);
  s.addText("The flow",{x:8.8,y:4.2,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:AMBER});
  s.addText(bullets(["Define the blueprint (above main)","Make one: Student s;","Fill fields with the dot","Read them the same way"],{fontSize:12.5}),{x:8.8,y:4.6,w:3.65,h:1.6,valign:"top"});
  s.addNotes("Full program: blueprint above main, then create and use a student. Note the ; after the struct's }. Live-code and run. Change the values to reinforce that the struct just organizes the data — the dot does the accessing.");
}

/* ---------------- 10 — ARRAY OF STRUCTS ---------------- */
{
  const s = slide();
  header(s, "Many Records: Array of Structs");
  code(s,0.6,1.9,6.8,2.6,[
    {text:"Student klass[3];",options:{color:"F4C77B",breakLine:true}},
    {text:"klass[0].name = \"Ana\";",options:{color:"F4C77B",breakLine:true}},
    {text:"klass[1].name = \"Ben\";",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << klass[0].name;  ",options:{color:"E8F4F6"}},{text:"// Ana",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,7.55,1.9,5.2,2.6,CARD);
  s.addText("Arrays + structs team up",{x:7.85,y:2.1,w:4.7,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText("An array of Student holds many records. Use [index] to pick a record, then a dot to pick its field.",
    {x:7.85,y:2.55,w:4.7,h:1.8,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  s.addText("klass[0].name  →  the name field of the FIRST student.  Loop through to process a whole class.",
    {x:0.6,y:4.75,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addText("Now the 40-student problem is easy: one array of Student, walked by a loop.",
    {x:0.6,y:5.35,w:12,h:0.5,fontFace:BODY,fontSize:14,color:MUTE});
  s.addNotes("Combine Weeks 9 and 12: an array where each slot is a whole record. klass[0].name = index picks the student, dot picks the field. This finally solves the 40-students-with-details problem cleanly. A loop can process every record. Keep it light — recognition, not mastery.");
}

/* ---------------- 11 — DIVIDER: ENUM ---------------- */
divider("Enumerations (enum)", "02", "A named set of fixed choices").addNotes(
  "Switch gears. An enum gives friendly NAMES to a small, fixed list of options — days, levels, statuses.");

/* ---------------- 12 — WHAT IS AN ENUM ---------------- */
{
  const s = slide();
  header(s, "What is an Enum?");
  card(s,0.6,1.8,6.0,4.5,WHITE);
  s.addText("An enum defines a variable that can only be one of a fixed set of named values.",
    {x:0.95,y:2.1,w:5.3,h:1.5,fontFace:BODY,fontSize:19,color:INK,valign:"top"});
  s.addText("You list the allowed options, and give each a clear name.",
    {x:0.95,y:3.7,w:5.3,h:1.2,fontFace:BODY,fontSize:16,color:MUTE,valign:"top"});
  card(s,6.95,1.8,5.8,4.5,CARD);
  s.addText("Analogy: a menu of choices",{x:7.3,y:2.05,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText("A difficulty setting can only be EASY, MEDIUM, or HARD — not \"purple\" or 57. An enum locks a variable to a clean list of valid options.",
    {x:7.3,y:2.65,w:5.1,h:1.9,fontFace:BODY,fontSize:15,color:MUTE,valign:"top"});
  code(s,7.3,4.6,5.1,1.0,[{text:"enum Difficulty {",options:{color:"E8F4F6",breakLine:true}},{text:"  EASY, MEDIUM, HARD };",options:{color:"F4C77B",breakLine:false}}]);
  s.addNotes("An enum = a fixed menu of named choices. A difficulty is EASY/MEDIUM/HARD — nothing else is valid. This prevents nonsense values and makes code readable. Everyday examples: days of the week, traffic light colors, order status.");
}

/* ---------------- 13 — USING ENUM ---------------- */
{
  const s = slide();
  header(s, "Defining and Using an Enum");
  code(s,0.6,1.9,7.2,3.0,[
    {text:"enum Difficulty { EASY, MEDIUM, HARD };",options:{color:"F4C77B",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"Difficulty level = MEDIUM;",options:{color:"F4C77B",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"if (level == HARD) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << \"Good luck!\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,7.95,1.9,4.8,3.0,CARD);
  s.addText("Behind the scenes",{x:8.25,y:2.1,w:4.3,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"Each name is really a number:\n",options:{fontSize:13.5,color:INK,breakLine:true,paraSpaceAfter:4}},
    {text:"EASY=0, MEDIUM=1, HARD=2\n\n",options:{fontFace:MONO,fontSize:13,color:GREEN,breakLine:true}},
    {text:"But you write the NAME, not the number — much clearer.",options:{fontSize:13.5,color:MUTE}},
  ],{x:8.25,y:2.55,w:4.3,h:2.3,fontFace:BODY,valign:"top"});
  s.addText("Use enum values just like normal values — assign them, compare them in ifs.",
    {x:0.6,y:5.1,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("Define the list, then declare a variable of that type. Under the hood the names are numbers (EASY=0, MEDIUM=1, HARD=2), but you never type the numbers — you use the readable names. Compare them in ifs just like any value. That readability is the whole point.");
}

/* ---------------- 14 — WHY ENUM ---------------- */
{
  const s = slide();
  header(s, "Why Bother? Readable Code");
  card(s,0.6,1.9,6.0,4.3,REDBG);
  s.addText("Without enum — magic numbers",{x:0.95,y:2.1,w:5.3,h:0.4,fontFace:BODY,fontSize:14.5,bold:true,color:RED});
  code(s,0.95,2.55,5.1,1.5,[
    {text:"int level = 1;",options:{color:"F6A5A0",breakLine:true}},
    {text:"if (level == 2) ...",options:{color:"F6A5A0",breakLine:false}},
  ]);
  s.addText("What does 1 mean? What is 2? A reader has to guess.",
    {x:0.95,y:4.2,w:5.1,h:1.0,fontFace:BODY,fontSize:13.5,color:REDINK,valign:"top"});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("With enum — clear names",{x:7.3,y:2.1,w:5.3,h:0.4,fontFace:BODY,fontSize:14.5,bold:true,color:GREEN});
  code(s,7.3,2.55,5.1,1.5,[
    {text:"Difficulty level = EASY;",options:{color:"E8F4F6",breakLine:true}},
    {text:"if (level == HARD) ...",options:{color:"9FE0B0",breakLine:false}},
  ]);
  s.addText("Anyone can read it instantly — the names explain themselves.",
    {x:7.3,y:4.2,w:5.1,h:1.0,fontFace:BODY,fontSize:13.5,color:MUTE,valign:"top"});
  s.addNotes("The payoff: enums replace 'magic numbers' (unexplained values like 1, 2) with self-explaining names. HARD tells you exactly what it means; 2 does not. Readable code is maintainable code — connect to the CLO 2 theme from functions week.");
}

/* ---------------- 15 — DIVIDER: WHICH ---------------- */
divider("Which One, When?", "03", "Choosing the right way to organize data").addNotes(
  "The CLO 3 skill: given a problem, pick the construct that fits — struct, enum, or array.");

/* ---------------- 16 — STRUCT vs ENUM ---------------- */
{
  const s = slide();
  header(s, "Struct vs Enum — When to Use");
  card(s,0.6,1.9,6.0,4.3,WHITE);
  badge(s,0.9,2.15,0.7,TEAL,"S");
  s.addText("Use a struct when…",{x:1.75,y:2.2,w:4.3,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  s.addText(bullets([
    "A \"thing\" has several attributes.",
    "The details are different types.",
    "Example: a student (name, age, grade).",
    "Example: a product (name, price, stock).",
  ],{fontSize:14.5,color:INK}),{x:1.0,y:3.0,w:5.2,h:3.0,valign:"top"});
  card(s,6.95,1.9,5.8,4.3,CARD);
  badge(s,7.25,2.15,0.7,AMBER,"E",DARK);
  s.addText("Use an enum when…",{x:8.1,y:2.2,w:4.3,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText(bullets([
    "A value must be ONE of a few options.",
    "The choices are fixed and named.",
    "Example: difficulty (easy/medium/hard).",
    "Example: day, status, direction.",
  ],{fontSize:14.5,color:INK}),{x:7.35,y:3.0,w:5.2,h:3.0,valign:"top"});
  s.addNotes("This is the identify-the-construct slide (CLO 3). Struct = a record with several attributes of different types. Enum = a variable limited to a small named set of choices. Quiz the class: 'a car with brand, year, price?' (struct) 'a traffic light: red/yellow/green?' (enum). They often combine — a struct field can BE an enum.");
}

/* ---------------- 17 — COMMON MISTAKES ---------------- */
{
  const s = slide();
  header(s, "Common Mistakes to Avoid");
  const rows=[["No ; after the struct's }","End the definition with  };"],["s name  (missing dot)","Use the dot: s.name"],["Using Student before defining it","Define the struct above main()"],["enum value with quotes: \"HARD\"","Names have no quotes: HARD"]];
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
  s.addNotes("The missing semicolon after the struct is #1 — it produces confusing errors on the NEXT line, so teach them to suspect it. The missing dot and 'use before define' are the others. enum names are identifiers, never strings. Match a stuck student's bug to a row.");
}

/* ---------------- 18 — PREDICT ---------------- */
{
  const s = slide();
  header(s, "Predict the Output");
  s.addText("Read each carefully. What prints?",{x:0.6,y:1.6,w:12,h:0.4,fontFace:BODY,fontSize:15,color:INK});
  code(s,0.6,2.15,5.9,2.8,[
    {text:"struct P { int x; int y; };",options:{color:"F4C77B",breakLine:true}},
    {text:"P a;",options:{color:"F4C77B",breakLine:true}},
    {text:"a.x = 3; a.y = 4;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << a.x + a.y;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  code(s,6.85,2.15,5.9,2.8,[
    {text:"enum Color { RED, GREEN, BLUE };",options:{color:"F4C77B",breakLine:true}},
    {text:"Color c = GREEN;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << c;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,0.6,5.1,5.9,0.95,CARD);
  s.addText([{text:"Answer:  ",options:{bold:true,color:TEAL,fontSize:15}},{text:"7   (3 + 4)",options:{color:INK,fontSize:15}}],{x:0.9,y:5.1,w:5.4,h:0.95,valign:"middle",fontFace:BODY});
  card(s,6.85,5.1,5.9,0.95,CARD);
  s.addText([{text:"Answer:  ",options:{bold:true,color:TEAL,fontSize:15}},{text:"1   (GREEN is the 2nd → index 1)",options:{color:INK,fontSize:15}}],{x:7.15,y:5.1,w:5.4,h:0.95,valign:"middle",fontFace:BODY});
  s.addNotes("Cover answers first. Left: dot-access and add fields → 7. Right: printing an enum shows its underlying number — GREEN is the 2nd name, so index 1. That surprises students and reinforces 'names are numbers underneath'. Reveal after they commit.");
}

/* ---------------- 19 — HANDS ON ---------------- */
{
  const s = slide();
  header(s, "Your Turn — Book Record");
  card(s,0.6,1.85,6.05,4.5,WHITE);
  s.addText("Task",{x:0.95,y:2.1,w:5,h:0.45,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  s.addText(bullets([
    "Define a struct Book with title, author, price.",
    "Make one book and fill its fields.",
    "Print the book's details neatly.",
    "Bonus: an enum Genre { FICTION, SCIENCE, HISTORY }.",
  ],{fontSize:14.5}),{x:0.95,y:2.55,w:5.4,h:3.3,valign:"top"});
  card(s,6.85,1.85,5.9,4.5,CARD);
  s.addText("Starter",{x:7.2,y:2.05,w:5,h:0.45,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  code(s,7.2,2.55,5.25,3.5,[
    {text:"struct Book {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    string title;",options:{color:"F4C77B",breakLine:true}},
    {text:"    string author;",options:{color:"F4C77B",breakLine:true}},
    {text:"    double price;",options:{color:"F4C77B",breakLine:true}},
    {text:"};",options:{color:"E8F4F6",breakLine:true}},
    {text:"Book b;  // b.title = ...",options:{color:"6F9BB0",breakLine:false}},
  ]);
  s.addNotes("Hands-on in class; pair students without a PC. Watch for the missing ; after the struct and missing dots. Fast finishers: make an array of 3 Books and print them with a loop, or add the Genre enum as a field. Keep it relaxed.");
}

/* ---------------- 20 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Recap — What We Learned Today");
  const items=[
    ["struct","bundle related fields, one name"],
    ["Member","a field inside: name, age…"],
    ["Dot ( . )","reach a member: s.age"],
    ["Array of structs","many records + a loop"],
    ["enum","a fixed set of named choices"],
    ["Which one","struct = record · enum = options"],
  ];
  const cols=2, cw=5.9, ch=1.3, x0=0.6, y0=1.75, gx=0.35, gy=0.28;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.28,cy+0.35,0.6,SEA,"✓");
    s.addText(it[0],{x:cx+1.05,y:cy+0.15,w:cw-1.2,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:INK});
    s.addText(it[1],{x:cx+1.05,y:cy+0.66,w:cw-1.2,h:0.55,fontFace:BODY,fontSize:12.5,color:MUTE});
  });
  s.addNotes("Recap by asking. The big idea: structs and enums let you MODEL real-world things in code — a student, a book, a difficulty setting. Praise them: they can now design their own data types, not just use the built-in ones.");
}

/* ---------------- 21 — CHECKPOINT + REVIEW ---------------- */
{
  const s = slide();
  header(s, "Review & Think Deeper");
  card(s,0.6,1.6,12.15,1.15,CARD);
  badge(s,0.9,1.85,0.65,AMBER,"?",DARK);
  s.addText([
    {text:"Checkpoint:  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"When would you use a struct, and when would you use an enum?",options:{color:INK,fontSize:16}},
  ],{x:1.75,y:1.6,w:10.7,h:1.15,fontFace:BODY,valign:"middle"});
  s.addText("Think deeper — discuss with a seatmate:",{x:0.7,y:2.95,w:11,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:MUTE});
  const qs=[
    "How is a struct different from an array?",
    "What does the dot ( . ) do in s.grade?",
    "Why is Difficulty level = HARD; clearer than int level = 2;?",
    "A car has a brand, year, and price. Struct or enum? Why?",
    "A traffic light is red, yellow, or green. Struct or enum? Why?",
  ];
  card(s,0.6,3.4,12.15,3.15,WHITE);
  s.addText(qs.map((q,i)=>({text:q,options:{bullet:{indent:20},breakLine:i!==qs.length-1,paraSpaceAfter:10,fontFace:BODY,fontSize:15,color:INK}})),
    {x:1.0,y:3.65,w:11.4,h:2.7,valign:"top"});
  s.addNotes("Checkpoint first (struct = bundle attributes; enum = pick one of a fixed set). Q4 (car → struct) and Q5 (traffic light → enum) are the CLO 3 identify skill — accept reasoning. Q1 and Q3 reinforce struct-vs-array and the readability payoff. Reward clear thinking.");
}

/* ---------------- 22 — NEXT WEEK PRIMER ---------------- */
{
  const s = slide(true);
  s.addText("See You Next Week!",{x:0.8,y:1.4,w:11.7,h:0.9,fontFace:HEAD,fontSize:40,bold:true,color:WHITE});
  s.addText("Week 14 — Object-Oriented Programming",{x:0.82,y:2.5,w:11.7,h:0.6,fontFace:BODY,fontSize:22,color:SEA});
  s.addText("We'll bundle data AND the actions that work on it — into objects.",
    {x:0.82,y:3.2,w:11.5,h:0.6,fontFace:BODY,fontSize:16,italic:true,color:"CFE9EC"});
  card(s,0.8,4.2,11.7,2.1,"0C384A");
  s.addText("Think about this before next week:",{x:1.1,y:4.4,w:11,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"A struct holds a student's data. But a real student can also DO things — enroll, take an exam, compute their average.\n",options:{fontSize:15,color:"E8F4F6",breakLine:true,paraSpaceAfter:8}},
    {text:"What if one unit could hold both the data AND the actions that belong with it? That's an object.",options:{fontSize:15,italic:true,color:"9FD9DD"}},
  ],{x:1.1,y:4.85,w:11.2,h:1.3,fontFace:BODY,valign:"top"});
  s.addNotes("End on curiosity, no home coding. (Week 13 is the Prefinal — this closes the pre-prefinal material.) The scenario previews OOP: a struct holds data; a class/object holds data AND behavior (actions). It's the natural next step from structs. Leave them intrigued.");
}

p.writeFile({ fileName: "/sessions/magical-cool-shannon/mnt/outputs/Week12_Struct_and_Enum.pptx" }).then(f=>console.log("WROTE", f, "slides:", n));
