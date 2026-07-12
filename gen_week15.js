const pptxgen = require("pptxgenjs");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "ITC 12";
p.title = "Computer Programming 1 - Week 15";

const DARK = "04293A", TEAL = "046E8F", SEA = "0F9D9D", AMBER = "F4A81D";
const INK = "1F3540", MUTE = "6A7C84", WHITE = "FFFFFF";
const CARD = "F2F8F9", LINEC = "D8E6EA", CODEBG = "062A3A", RED = "C0392B", REDBG = "FBEEEC", REDINK = "92392B", GREEN = "1E7B4F";
const HEAD = "Cambria", BODY = "Calibri", MONO = "Courier New";
const WK = "W15";

let n = 0;
function slide(dark) {
  n++;
  const s = p.addSlide();
  s.background = { color: dark ? DARK : WHITE };
  if (!dark) {
    s.addText("ITC 12 · Computer Programming 1 · Week 15", { x:0.5, y:7.08, w:8, h:0.3, fontFace:BODY, fontSize:9, color:MUTE });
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

/* ---------------- 1 — TITLE ---------------- */
{
  const s = slide(true);
  s.addText("COMPUTER PROGRAMMING 1", { x:0.8, y:1.5, w:11.7, h:0.6, fontFace:BODY, fontSize:18, color:SEA, charSpacing:3 });
  s.addText("Constructors", { x:0.8, y:2.05, w:11.7, h:1.3, fontFace:HEAD, fontSize:50, bold:true, color:WHITE });
  s.addText("Week 15 — Setting up an object the moment it's created",
    { x:0.82, y:3.45, w:11.7, h:0.6, fontFace:BODY, fontSize:18, italic:true, color:"CFE9EC" });
  badge(s, 0.85, 4.65, 0.55, AMBER, "15", DARK);
  s.addText("Give every new object its starting values automatically.",
    { x:1.55, y:4.65, w:10.8, h:0.55, fontFace:BODY, fontSize:15, color:"9FD9DD", valign:"middle" });
  s.addText("Southland College · School of Engineering, Computer Studies and Architecture",
    { x:0.82, y:6.6, w:11.7, h:0.4, fontFace:BODY, fontSize:12, color:"7FB6BC" });
  s.addNotes("INSTRUCTOR NOTE (cohort): Constructors are a small, friendly addition to classes. Keep it concrete: a constructor is 'setup that runs by itself when the object is born'. Open with last week's pain — making a Dog then setting d.name separately, easy to forget. A constructor fixes that. Use the phone-first-boot analogy.");
}

/* ---------------- 2 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Last Meeting — Quick Recap");
  const items=[
    ["Class","the blueprint / template"],
    ["Object","a real thing built from a class"],
    ["Attributes","the data (what it HAS)"],
    ["Methods","the actions (what it DOES)"],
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
    {text:"We made a Dog, then set d.name on the next line. What if we forget? The dog has no name. Can we set it up automatically?",options:{color:INK,fontSize:16}},
  ],{x:1.85,y:4.95,w:10.6,h:1.4,fontFace:BODY,valign:"middle"});
  s.addNotes("Recall classes/objects. The warm-up surfaces the gap: creating an object leaves its data unset until we remember to fill it. That's fragile. Constructors close the gap by initializing automatically.");
}

/* ---------------- 3 — OBJECTIVES ---------------- */
{
  const s = slide();
  header(s, "Today's Learning Objectives");
  card(s,0.6,1.7,7.7,4.9,WHITE);
  s.addText("By the end of this meeting, you will be able to:", {x:0.95,y:1.95,w:7,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  const objs=[
    "Explain what a constructor is and when it runs.",
    "State the two rules: same name as the class, no return type.",
    "Write a constructor that sets an object's starting values.",
    "Use a constructor with parameters when creating an object.",
    "Use this-> to tell an attribute apart from a parameter.",
    "Explain why constructors make objects safer to use.",
  ];
  s.addText(bullets(objs,{fontSize:15,color:INK,paraSpaceAfter:9}), {x:0.95,y:2.5,w:7,h:3.9,valign:"top"});
  card(s,8.6,1.7,4.2,4.9,CARD);
  s.addText("Curriculum Alignment",{x:8.9,y:1.95,w:3.6,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  badge(s,8.9,2.55,0.7,AMBER,"CLO 1",DARK);
  s.addText([
    {text:"CLO 1\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain fundamental computing concepts in basic C++ programs, including object-oriented concepts.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:9.75,y:2.5,w:2.85,h:1.6,valign:"top",fontFace:BODY});
  s.addText([
    {text:"Week 15 ILO\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain the purpose and use of constructors in object initialization.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:8.9,y:4.35,w:3.7,h:2.0,valign:"top",fontFace:BODY});
  s.addNotes("Read aloud. CLO 1 — explain purpose and use. The two rules (Objective 2) are the memorable core: same name as the class, no return type. Objective 5 is the 'why' — safer, initialized objects.");
}

/* ---------------- 4 — THE PROBLEM ---------------- */
{
  const s = slide();
  header(s, "The Problem: Easy to Forget Setup");
  card(s,0.6,1.9,6.0,4.3,REDBG);
  s.addText("Set data manually, line by line",{x:0.95,y:2.15,w:5.3,h:0.4,fontFace:BODY,fontSize:14.5,bold:true,color:RED});
  code(s,0.95,2.6,5.1,2.0,[
    {text:"Dog d;",options:{color:"F6A5A0",breakLine:true}},
    {text:"d.name = \"Bantay\";",options:{color:"F6A5A0",breakLine:true}},
    {text:"// forgot this line?",options:{color:"F6A5A0",breakLine:true}},
    {text:"d.bark();  // no name!",options:{color:"F6A5A0",breakLine:false}},
  ]);
  s.addText("If you forget to set the data, the object is used half-empty — a common bug.",
    {x:0.95,y:4.75,w:5.1,h:1.0,fontFace:BODY,fontSize:13.5,color:REDINK,valign:"top"});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("The idea",{x:7.3,y:2.15,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:TEAL});
  s.addText("What if creating the object AND setting its starting data happened in one step — automatically?",
    {x:7.3,y:2.65,w:5.1,h:1.6,fontFace:BODY,fontSize:16,color:INK,valign:"top"});
  s.addText("That's a constructor.",{x:7.3,y:4.4,w:5.1,h:0.6,fontFace:BODY,fontSize:18,bold:true,italic:true,color:AMBER});
  s.addNotes("Show the fragility: two separate steps mean you can forget the second, leaving the object half-set. A constructor fuses creation and initialization into one guaranteed step. That reliability is the whole motivation.");
}

/* ---------------- 5 — DIVIDER: CONSTRUCTORS ---------------- */
divider("Constructors", "01", "Automatic setup when an object is born").addNotes(
  "A constructor is like the first-time setup that runs the moment you switch on a new phone — you don't trigger it, it just happens.");

/* ---------------- 6 — WHAT IS A CONSTRUCTOR ---------------- */
{
  const s = slide();
  header(s, "What is a Constructor?");
  card(s,0.6,1.8,6.0,4.5,WHITE);
  s.addText("A constructor is a special method that runs automatically when an object is created.",
    {x:0.95,y:2.1,w:5.3,h:1.5,fontFace:BODY,fontSize:19,color:INK,valign:"top"});
  s.addText("Its usual job: set the object's starting values, so it's ready to use right away.",
    {x:0.95,y:3.7,w:5.3,h:1.3,fontFace:BODY,fontSize:16,color:MUTE,valign:"top"});
  card(s,6.95,1.8,5.8,4.5,CARD);
  s.addText("Analogy: new phone setup",{x:7.3,y:2.05,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText("The first time you power on a new phone, a setup runs by itself — language, time, account. You don't start it; it just happens. A constructor is that automatic setup for an object.",
    {x:7.3,y:2.65,w:5.1,h:2.5,fontFace:BODY,fontSize:15,color:MUTE,valign:"top"});
  s.addNotes("Key phrase: 'runs automatically when the object is created' — you never call it by name. Its job is to initialize. Phone-first-boot analogy: setup you don't trigger, it just runs. Repeat 'automatic' — that's what separates it from a normal method.");
}

/* ---------------- 7 — THE RULES ---------------- */
{
  const s = slide();
  header(s, "The Two Rules");
  const rules=[["Same name as the class","If the class is Dog, the constructor is Dog( )",TEAL],["No return type","Not even void — just the name",AMBER]];
  rules.forEach((r,i)=>{
    const cx=0.6+i*6.25;
    card(s,cx,1.95,5.9,2.5,WHITE);
    badge(s,cx+0.35,cx===0.6?2.3:2.3,0.85,r[2],String(i+1),i===1?DARK:WHITE);
    s.addText(r[0],{x:cx+1.4,y:2.25,w:4.3,h:0.6,fontFace:BODY,fontSize:19,bold:true,color:INK});
    s.addText(r[1],{x:cx+1.4,y:2.95,w:4.3,h:1.2,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  });
  code(s,0.6,4.9,12.15,1.4,[
    {text:"class Dog {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    Dog() { ... }   ",options:{color:"F4C77B"}},{text:"// same name as class, no return type",options:{color:"6F9BB0",breakLine:false}},
  ]);
  s.addNotes("Two rules, easy to remember: (1) the constructor's name is EXACTLY the class name; (2) it has NO return type — not even void. If you see a 'method' named like the class with no return type, it's a constructor. Write these on the board; they're the whole syntax.");
}

/* ---------------- 8 — CONSTRUCTOR WITH PARAMS ---------------- */
{
  const s = slide();
  header(s, "A Constructor with Parameters");
  code(s,0.6,1.85,7.4,3.4,[
    {text:"class Dog {",options:{color:"E8F4F6",breakLine:true}},
    {text:"public:",options:{color:"7FD4E0",breakLine:true}},
    {text:"    string name;",options:{color:"F4C77B",breakLine:true}},
    {text:"    Dog(string n) {   ",options:{color:"E8F4F6"}},{text:"// constructor",options:{color:"6F9BB0",breakLine:true}},
    {text:"        name = n;",options:{color:"F4C77B",breakLine:true}},
    {text:"    }",options:{color:"E8F4F6",breakLine:true}},
    {text:"};",options:{color:"E8F4F6",breakLine:true}},
    {text:"Dog d(\"Bantay\");  ",options:{color:"F4C77B"}},{text:"// setup runs now",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,8.25,1.85,4.5,3.4,CARD);
  s.addText("One clean step",{x:8.55,y:2.05,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText("Dog d(\"Bantay\"); creates the dog AND sets its name in one line. The value in ( ) is passed to the constructor.",
    {x:8.55,y:2.5,w:4.0,h:2.5,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  s.addText("The name in ( ) when you make the object flows into the constructor's parameter n.",
    {x:0.6,y:5.45,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("Now creation and setup happen together: Dog d(\"Bantay\") makes the dog AND names it. The \"Bantay\" argument goes into the constructor's parameter n, which is stored in name. Live-code it and call d.bark() — no separate d.name line needed. This is the payoff.");
}

/* ---------------- 8b — THE this-> POINTER ---------------- */
{
  const s = slide();
  header(s, "The this-> Pointer");
  s.addText("What if the parameter has the SAME name as the attribute?",
    {x:0.6,y:1.55,w:12,h:0.4,fontFace:BODY,fontSize:16,color:INK});
  card(s,0.6,2.05,6.0,3.5,REDBG);
  s.addText("Same name = confusion",{x:0.95,y:2.25,w:5,h:0.4,fontFace:BODY,fontSize:14.5,bold:true,color:RED});
  code(s,0.95,2.7,5.1,1.7,[
    {text:"Dog(string name) {",options:{color:"F6A5A0",breakLine:true}},
    {text:"    name = name;",options:{color:"F6A5A0",breakLine:true}},
    {text:"}  // both are the",options:{color:"F6A5A0",breakLine:true}},
    {text:"   // parameter!",options:{color:"F6A5A0",breakLine:false}},
  ]);
  s.addText("Plain name means the parameter — so the object's attribute never gets set.",
    {x:0.95,y:4.5,w:5.1,h:0.9,fontFace:BODY,fontSize:13.5,color:REDINK,valign:"top"});
  card(s,6.95,2.05,5.8,3.5,CARD);
  s.addText("Fix it with this->",{x:7.3,y:2.25,w:5,h:0.4,fontFace:BODY,fontSize:14.5,bold:true,color:GREEN});
  code(s,7.3,2.7,5.1,1.7,[
    {text:"Dog(string name) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    this->name = name;",options:{color:"F4C77B",breakLine:true}},
    {text:"}  // attribute = param",options:{color:"9FE0B0",breakLine:false}},
  ]);
  s.addText("this->name is THIS object's name attribute. name (alone) is the parameter.",
    {x:7.3,y:4.5,w:5.1,h:0.9,fontFace:BODY,fontSize:13.5,color:MUTE,valign:"top"});
  s.addText([
    {text:"this",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:15}},
    {text:" is a pointer to the current object — and  ",options:{fontFace:BODY,fontSize:15,color:INK}},
    {text:"->",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:15}},
    {text:" reaches a member through a pointer (remember Week 11).",options:{fontFace:BODY,fontSize:15,color:INK}},
  ],{x:0.6,y:5.75,w:12,h:0.5,fontFace:BODY,valign:"middle"});
  s.addNotes("this is a hidden pointer every object has, pointing to itself. this->name means 'THIS object's name field'. The arrow -> is the pointer's member access from Week 11 (a pointer uses ->, a plain object uses the dot). Main use: when a constructor parameter shares a name with an attribute, this->name clears up which is which. You don't need this-> when the names differ (like name = n), but many programmers use the same names on purpose and rely on this->.");
}

/* ---------------- 9 — BEFORE / AFTER ---------------- */
{
  const s = slide();
  header(s, "Before and After");
  card(s,0.6,1.9,6.0,4.3,REDBG);
  s.addText("Without a constructor",{x:0.95,y:2.1,w:5.3,h:0.4,fontFace:BODY,fontSize:14.5,bold:true,color:RED});
  code(s,0.95,2.55,5.1,1.6,[
    {text:"Dog d;",options:{color:"F6A5A0",breakLine:true}},
    {text:"d.name = \"Bantay\";",options:{color:"F6A5A0",breakLine:true}},
    {text:"// 2 steps, easy to skip",options:{color:"F6A5A0",breakLine:false}},
  ]);
  s.addText("The object exists before it's ready.",{x:0.95,y:4.3,w:5.1,h:0.6,fontFace:BODY,fontSize:13.5,color:REDINK,valign:"top"});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("With a constructor",{x:7.3,y:2.1,w:5.3,h:0.4,fontFace:BODY,fontSize:14.5,bold:true,color:GREEN});
  code(s,7.3,2.55,5.1,1.6,[
    {text:"Dog d(\"Bantay\");",options:{color:"E8F4F6",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"// 1 step, always ready",options:{color:"9FE0B0",breakLine:false}},
  ]);
  s.addText("Created and set up together — you can't forget.",{x:7.3,y:4.3,w:5.1,h:0.6,fontFace:BODY,fontSize:13.5,color:MUTE,valign:"top"});
  s.addNotes("The contrast that sells constructors: two forgettable steps become one reliable step. The object is never in a half-built state. Fewer bugs, cleaner code. This is the CLO-1 'why' — objects that are safe to use immediately.");
}

/* ---------------- 10 — DEFAULT CONSTRUCTOR ---------------- */
{
  const s = slide();
  header(s, "Default Constructor (No Values)");
  code(s,0.6,1.9,7.4,2.8,[
    {text:"class Dog {",options:{color:"E8F4F6",breakLine:true}},
    {text:"public:",options:{color:"7FD4E0",breakLine:true}},
    {text:"    string name;",options:{color:"F4C77B",breakLine:true}},
    {text:"    Dog() { name = \"Unknown\"; }",options:{color:"E8F4F6",breakLine:true}},
    {text:"};",options:{color:"E8F4F6",breakLine:true}},
    {text:"Dog d;  ",options:{color:"F4C77B"}},{text:"// name is \"Unknown\"",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,8.25,1.9,4.5,2.8,CARD);
  s.addText("No arguments needed",{x:8.55,y:2.1,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText("A constructor with no parameters is the default constructor. It gives sensible starting values when none are provided.",
    {x:8.55,y:2.55,w:4.0,h:2.1,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  s.addText("Dog d;  still runs a constructor — the one with no parameters.",
    {x:0.6,y:4.95,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("The default (no-parameter) constructor runs when you write Dog d; with no ( ). It sets safe defaults ('Unknown'). Point out that even Dog d; triggers a constructor. Note: if you write NO constructor at all, C++ supplies a hidden empty one — but once you add a parameterized one, provide a default too if you still want Dog d; to work.");
}

/* ---------------- 11 — MULTIPLE CONSTRUCTORS ---------------- */
{
  const s = slide();
  header(s, "You Can Have More Than One");
  code(s,0.6,1.9,7.4,3.2,[
    {text:"class Dog {",options:{color:"E8F4F6",breakLine:true}},
    {text:"public:",options:{color:"7FD4E0",breakLine:true}},
    {text:"    string name;",options:{color:"F4C77B",breakLine:true}},
    {text:"    Dog() { name = \"Unknown\"; }",options:{color:"E8F4F6",breakLine:true}},
    {text:"    Dog(string n) { name = n; }",options:{color:"E8F4F6",breakLine:true}},
    {text:"};",options:{color:"E8F4F6",breakLine:true}},
    {text:"Dog a;            ",options:{color:"F4C77B"}},{text:"// Unknown",options:{color:"6F9BB0",breakLine:true}},
    {text:"Dog b(\"Bantay\");  ",options:{color:"F4C77B"}},{text:"// Bantay",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,8.25,1.9,4.5,3.2,CARD);
  s.addText("Pick by the arguments",{x:8.55,y:2.1,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText("A class can have several constructors. C++ picks the one that matches the values you pass when creating the object.",
    {x:8.55,y:2.55,w:4.0,h:2.4,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  s.addText("No value → the default runs.  A name → the one-parameter version runs.",
    {x:0.6,y:5.35,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("A class can offer several constructors; C++ chooses by the arguments you supply (this is overloading, from the functions idea). Dog a; → default; Dog b(\"Bantay\") → parameterized. Keep it light — the takeaway is flexibility, not the term 'overloading'.");
}

/* ---------------- 12 — WORKED EXAMPLE ---------------- */
{
  const s = slide();
  header(s, "Putting It Together");
  code(s,0.6,1.8,7.7,4.4,[
    {text:"class Student {",options:{color:"E8F4F6",breakLine:true}},
    {text:"public:",options:{color:"7FD4E0",breakLine:true}},
    {text:"    string name;  int age;",options:{color:"F4C77B",breakLine:true}},
    {text:"    Student(string n, int a) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"        name = n;  age = a;",options:{color:"F4C77B",breakLine:true}},
    {text:"    }",options:{color:"E8F4F6",breakLine:true}},
    {text:"};",options:{color:"E8F4F6",breakLine:true}},
    {text:"Student s(\"Ana\", 17);",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << s.name << \", \" << s.age;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.5,1.8,4.25,2.0,DARK);
  s.addText("Output",{x:8.8,y:2.0,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:SEA});
  s.addShape("rect",{x:8.8,y:2.5,w:3.65,h:1.2,fill:{color:"000000"}});
  s.addText("Ana, 17",{x:9.0,y:2.65,w:3.4,h:0.9,fontFace:MONO,fontSize:15,color:"5AE68A",valign:"top"});
  card(s,8.5,4.05,4.25,2.15,CARD);
  s.addText("Two values at once",{x:8.8,y:4.2,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:AMBER});
  s.addText("The constructor takes a name AND an age, and sets both — the student is ready in one line.",
    {x:8.8,y:4.6,w:3.65,h:1.5,fontFace:BODY,fontSize:13.5,color:MUTE,valign:"top"});
  s.addNotes("Full program with a two-parameter constructor. Student s(\"Ana\", 17) creates and fully sets up the student in one line. Live-code and run. Note the arguments match the parameters in order: \"Ana\"→n, 17→a. Clean, complete objects from the start.");
}

/* ---------------- 13 — COMMON MISTAKES ---------------- */
{
  const s = slide();
  header(s, "Common Mistakes to Avoid");
  const rows=[["void Dog() { ... }","No return type — remove void"],["Constructor named differently","Name must match the class exactly"],["Dog d; but only a Dog(string)","Add a no-parameter constructor too"],["Wrong number of arguments","Match the constructor's parameters"]];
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
  s.addNotes("The #1 mistake is adding a return type (void Dog()) — that makes it a normal method, not a constructor, and the auto-run stops. Name must match the class exactly. If you write only a parameterized constructor, Dog d; breaks — add a default too. Match a stuck student's error to a row.");
}

/* ---------------- 14 — PREDICT ---------------- */
{
  const s = slide();
  header(s, "Predict the Output");
  code(s,0.6,2.0,7.4,3.4,[
    {text:"class Box {",options:{color:"E8F4F6",breakLine:true}},
    {text:"public:",options:{color:"7FD4E0",breakLine:true}},
    {text:"    int size;",options:{color:"F4C77B",breakLine:true}},
    {text:"    Box() { size = 1; }",options:{color:"E8F4F6",breakLine:true}},
    {text:"    Box(int s) { size = s; }",options:{color:"E8F4F6",breakLine:true}},
    {text:"};",options:{color:"E8F4F6",breakLine:true}},
    {text:"Box a;  Box b(7);",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << a.size << \" \" << b.size;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.25,2.0,4.5,3.4,CARD);
  s.addText("Work it out",{x:8.55,y:2.2,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"Box a; → default → size 1\n\n",options:{fontSize:14,color:INK,breakLine:true}},
    {text:"Box b(7); → the int one → size 7",options:{fontSize:14,color:INK}},
  ],{x:8.55,y:2.65,w:4.0,h:2.0,fontFace:BODY,valign:"top"});
  card(s,0.6,5.6,12.15,0.75,CARD);
  s.addText([{text:"Answer:  ",options:{bold:true,color:TEAL,fontSize:15}},{text:"1 7   — each object ran the constructor that matched its arguments.",options:{color:INK,fontSize:15}}],{x:1.0,y:5.6,w:11.4,h:0.75,valign:"middle",fontFace:BODY});
  s.addNotes("Cover the answer. Box a; runs the default (size 1); Box b(7) runs the int constructor (size 7) → '1 7'. Reinforces that C++ picks the constructor by the arguments. Reveal after they commit.");
}

/* ---------------- 15 — HANDS ON ---------------- */
{
  const s = slide();
  header(s, "Your Turn — Give It a Constructor");
  card(s,0.6,1.85,6.05,4.5,WHITE);
  s.addText("Task",{x:0.95,y:2.1,w:5,h:0.45,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  s.addText(bullets([
    "Make a class Book with title and price.",
    "Add a constructor Book(string t, double p).",
    "Create a book in ONE line with values.",
    "Print its title and price.",
  ],{fontSize:14.5}),{x:0.95,y:2.55,w:5.4,h:3.2,valign:"top"});
  card(s,6.85,1.85,5.9,4.5,CARD);
  s.addText("Starter",{x:7.2,y:2.05,w:5,h:0.45,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  code(s,7.2,2.55,5.25,3.6,[
    {text:"class Book {",options:{color:"E8F4F6",breakLine:true}},
    {text:"public:",options:{color:"7FD4E0",breakLine:true}},
    {text:"    string title;  double price;",options:{color:"F4C77B",breakLine:true}},
    {text:"    Book(string t, double p) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"        // title = t;  price = p;",options:{color:"6F9BB0",breakLine:true}},
    {text:"    }",options:{color:"E8F4F6",breakLine:true}},
    {text:"};",options:{color:"E8F4F6",breakLine:false}},
  ]);
  s.addNotes("Hands-on in class; pair students without a PC. Watch for a return type on the constructor, a name that doesn't match, and mismatched arguments. Fast finishers: add a default constructor too, or a showInfo() method. Keep it relaxed.");
}

/* ---------------- 16 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Recap — What We Learned Today");
  const items=[
    ["Constructor","special method, runs at creation"],
    ["Rule 1","same name as the class"],
    ["Rule 2","no return type (not even void)"],
    ["With parameters","pass starting values in ( )"],
    ["Default","no-parameter version"],
    ["Why","objects are set up and safe to use"],
  ];
  const cols=2, cw=5.9, ch=1.3, x0=0.6, y0=1.75, gx=0.35, gy=0.28;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.28,cy+0.35,0.6,SEA,"✓");
    s.addText(it[0],{x:cx+1.05,y:cy+0.15,w:cw-1.2,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:INK});
    s.addText(it[1],{x:cx+1.05,y:cy+0.66,w:cw-1.2,h:0.55,fontFace:BODY,fontSize:12.5,color:MUTE});
  });
  s.addNotes("Recap by asking. Re-chant the two rules: same name, no return type. The takeaway: constructors guarantee an object is ready the moment it's made. Praise them — their objects now set themselves up.");
}

/* ---------------- 17 — CHECKPOINT + REVIEW ---------------- */
{
  const s = slide();
  header(s, "Review & Think Deeper");
  card(s,0.6,1.6,12.15,1.15,CARD);
  badge(s,0.9,1.85,0.65,AMBER,"?",DARK);
  s.addText([
    {text:"Checkpoint:  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"What are the two rules for writing a constructor?",options:{color:INK,fontSize:16}},
  ],{x:1.75,y:1.6,w:10.7,h:1.15,fontFace:BODY,valign:"middle"});
  s.addText("Think deeper — discuss with a seatmate:",{x:0.7,y:2.95,w:11,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:MUTE});
  const qs=[
    "When does a constructor run, and who calls it?",
    "How is a constructor different from a normal method?",
    "Why does creating an object in one line reduce bugs?",
    "What is a default constructor, and when does it run?",
    "How does C++ decide which constructor to use?",
  ];
  card(s,0.6,3.4,12.15,3.15,WHITE);
  s.addText(qs.map((q,i)=>({text:q,options:{bullet:{indent:20},breakLine:i!==qs.length-1,paraSpaceAfter:10,fontFace:BODY,fontSize:15,color:INK}})),
    {x:1.0,y:3.65,w:11.4,h:2.7,valign:"top"});
  s.addNotes("Checkpoint first (same name as the class; no return type). Q1 (runs automatically at creation, nobody calls it by name) and Q2 (no return type, auto-run) target the core concept. Q3 is the CLO-1 'why' — safer objects. Accept plain-English reasoning.");
}

/* ---------------- 18 — NEXT WEEK PRIMER ---------------- */
{
  const s = slide(true);
  s.addText("See You Next Week!",{x:0.8,y:1.4,w:11.7,h:0.9,fontFace:HEAD,fontSize:40,bold:true,color:WHITE});
  s.addText("Week 16 — Encapsulation",{x:0.82,y:2.5,w:11.7,h:0.6,fontFace:BODY,fontSize:22,color:SEA});
  s.addText("We'll protect an object's data by controlling who can touch it.",
    {x:0.82,y:3.2,w:11.5,h:0.6,fontFace:BODY,fontSize:16,italic:true,color:"CFE9EC"});
  card(s,0.8,4.2,11.7,2.1,"0C384A");
  s.addText("Think about this before next week:",{x:1.1,y:4.4,w:11,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"A bank account's balance shouldn't be set to any random number from outside — deposits and withdrawals should go through proper checks.\n",options:{fontSize:15,color:"E8F4F6",breakLine:true,paraSpaceAfter:8}},
    {text:"How can a class HIDE its data and only allow safe, controlled changes?",options:{fontSize:15,italic:true,color:"9FD9DD"}},
  ],{x:1.1,y:4.85,w:11.2,h:1.3,fontFace:BODY,valign:"top"});
  s.addNotes("End on curiosity, no home coding. The bank-account scenario previews encapsulation: hiding data (private) and exposing safe methods to change it. This finally explains the public: we've been writing. Natural close to the OOP arc. Leave them intrigued.");
}

p.writeFile({ fileName: "/sessions/magical-cool-shannon/mnt/outputs/Week15_Constructors.pptx" }).then(f=>console.log("WROTE", f, "slides:", n));
