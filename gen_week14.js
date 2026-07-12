const pptxgen = require("pptxgenjs");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "ITC 12";
p.title = "Computer Programming 1 - Week 14";

const DARK = "04293A", TEAL = "046E8F", SEA = "0F9D9D", AMBER = "F4A81D";
const INK = "1F3540", MUTE = "6A7C84", WHITE = "FFFFFF";
const CARD = "F2F8F9", LINEC = "D8E6EA", CODEBG = "062A3A", RED = "C0392B", REDBG = "FBEEEC", REDINK = "92392B", GREEN = "1E7B4F";
const HEAD = "Cambria", BODY = "Calibri", MONO = "Courier New";
const WK = "W14";

let n = 0;
function slide(dark) {
  n++;
  const s = p.addSlide();
  s.background = { color: dark ? DARK : WHITE };
  if (!dark) {
    s.addText("ITC 12 · Computer Programming 1 · Week 14", { x:0.5, y:7.08, w:8, h:0.3, fontFace:BODY, fontSize:9, color:MUTE });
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
  s.addText("Object-Oriented Programming", { x:0.8, y:2.05, w:11.9, h:1.3, fontFace:HEAD, fontSize:40, bold:true, color:WHITE });
  s.addText("Week 14 — Classes and Objects: data and actions together",
    { x:0.82, y:3.4, w:11.7, h:0.6, fontFace:BODY, fontSize:18, italic:true, color:"CFE9EC" });
  badge(s, 0.85, 4.6, 0.55, AMBER, "14", DARK);
  s.addText("Model real things in code — what they ARE, and what they can DO.",
    { x:1.55, y:4.6, w:10.8, h:0.55, fontFace:BODY, fontSize:15, color:"9FD9DD", valign:"middle" });
  s.addText("Southland College · School of Engineering, Computer Studies and Architecture",
    { x:0.82, y:6.6, w:11.7, h:0.4, fontFace:BODY, fontSize:12, color:"7FB6BC" });
  s.addNotes("INSTRUCTOR NOTE (cohort): OOP sounds scary but is intuitive — it's how we naturally think about real objects. Keep it conceptual (class = blueprint, object = the real thing). Open with the student-record callback: a struct held data; today's 'object' holds data AND actions. Defer public/private details to the encapsulation week; use public here so examples run.");
}

/* ---------------- 2 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Last Meeting — Quick Recap");
  const items=[
    ["struct","bundle related fields under one name"],
    ["Member / dot","reach a field: s.age"],
    ["Array of structs","many records + a loop"],
    ["enum","a fixed set of named choices"],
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
    {text:"A struct stores a student's data. But a real student also DOES things — enroll, take a test. How do we bundle data AND actions together?",options:{color:INK,fontSize:16}},
  ],{x:1.85,y:4.95,w:10.6,h:1.4,fontFace:BODY,valign:"middle"});
  s.addNotes("Recall structs bundle data. The warm-up pushes further: real things also have behavior. OOP joins data + actions into one unit — a class. That's today's leap.");
}

/* ---------------- 3 — OBJECTIVES ---------------- */
{
  const s = slide();
  header(s, "Today's Learning Objectives");
  card(s,0.6,1.7,7.7,4.9,WHITE);
  s.addText("By the end of this meeting, you will be able to:", {x:0.95,y:1.95,w:7,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  const objs=[
    "Explain what object-oriented programming is.",
    "Explain the difference between a class and an object.",
    "Define a class with attributes (data) and methods (actions).",
    "Create an object and call its methods with the dot ( . ).",
    "Explain how classes model real-world things.",
  ];
  s.addText(bullets(objs,{fontSize:15,color:INK,paraSpaceAfter:11}), {x:0.95,y:2.5,w:7,h:3.9,valign:"top"});
  card(s,8.6,1.7,4.2,4.9,CARD);
  s.addText("Curriculum Alignment",{x:8.9,y:1.95,w:3.6,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  badge(s,8.9,2.55,0.7,AMBER,"CLO 1",DARK);
  s.addText([
    {text:"CLO 1\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain fundamental computing concepts in basic C++ programs, including object-oriented programming concepts.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:9.75,y:2.5,w:2.85,h:1.6,valign:"top",fontFace:BODY});
  s.addText([
    {text:"Week 14 ILO\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain the fundamental object-oriented programming concepts of classes and objects.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:8.9,y:4.35,w:3.7,h:2.0,valign:"top",fontFace:BODY});
  s.addNotes("Read aloud. This is CLO 1 — 'explain the concepts'. The goal is understanding class vs object and data vs actions, not mastering advanced OOP. Keep expectations gentle and conceptual.");
}

/* ---------------- 4 — DATA + BEHAVIOR ---------------- */
{
  const s = slide();
  header(s, "From Data to Data + Actions");
  card(s,0.6,1.9,6.0,4.3,CARD);
  s.addText("A struct (last week)",{x:0.95,y:2.15,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:MUTE});
  s.addText("Holds only DATA about a student:",{x:0.95,y:2.6,w:5.1,h:0.5,fontFace:BODY,fontSize:14,color:INK});
  s.addText(bullets(["name","age","grade"],{fontSize:15,color:INK}),{x:1.1,y:3.1,w:4.8,h:1.8,valign:"top"});
  card(s,6.95,1.9,5.8,4.3,WHITE);
  s.addText("An object (today)",{x:7.3,y:2.15,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:TEAL});
  s.addText("Holds DATA and ACTIONS together:",{x:7.3,y:2.6,w:5.1,h:0.5,fontFace:BODY,fontSize:14,color:INK});
  s.addText([
    {text:"Data:  ",options:{bold:true,color:TEAL,fontSize:15}},
    {text:"name, age, grade\n",options:{color:INK,fontSize:15,breakLine:true,paraSpaceAfter:8}},
    {text:"Actions:  ",options:{bold:true,color:AMBER,fontSize:15}},
    {text:"enroll(), takeExam(), showInfo()",options:{color:INK,fontSize:15}},
  ],{x:7.3,y:3.1,w:5.1,h:2.0,fontFace:BODY,valign:"top"});
  s.addNotes("The core shift: structs hold only data; objects hold data AND the actions that work on that data, bundled together. A student isn't just facts — a student can DO things. That bundling of state + behavior is the essence of OOP.");
}

/* ---------------- 5 — DIVIDER: CLASSES & OBJECTS ---------------- */
divider("Classes & Objects", "01", "The blueprint and the real thing").addNotes(
  "Two words to nail: class = the blueprint/template; object = an actual thing built from it.");

/* ---------------- 6 — WHAT IS OOP ---------------- */
{
  const s = slide();
  header(s, "What is OOP?");
  card(s,0.6,1.8,6.0,4.5,WHITE);
  s.addText("Object-Oriented Programming builds programs out of objects — units that combine data and the actions on that data.",
    {x:0.95,y:2.1,w:5.3,h:1.7,fontFace:BODY,fontSize:18,color:INK,valign:"top"});
  s.addText("It lets us model real-world things the way we already think about them.",
    {x:0.95,y:3.9,w:5.3,h:1.2,fontFace:BODY,fontSize:16,color:MUTE,valign:"top"});
  card(s,6.95,1.8,5.8,4.5,CARD);
  s.addText("Think about a phone",{x:7.3,y:2.05,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText([
    {text:"What it HAS (data):\n",options:{fontSize:15,bold:true,color:TEAL,breakLine:true,paraSpaceAfter:4}},
    {text:"brand, battery level, number\n\n",options:{fontSize:15,color:MUTE,breakLine:true}},
    {text:"What it DOES (actions):\n",options:{fontSize:15,bold:true,color:AMBER,breakLine:true,paraSpaceAfter:4}},
    {text:"call(), text(), takePhoto()",options:{fontSize:15,color:MUTE}},
  ],{x:7.3,y:2.65,w:5.1,h:3.4,fontFace:BODY,valign:"top"});
  s.addNotes("OOP = programming with objects that combine data + behavior. Use the phone: it HAS a brand and battery (data) and DOES call/text/photo (actions). We already think of the world as objects with properties and abilities — OOP mirrors that. Reassure: this is natural, not abstract.");
}

/* ---------------- 7 — CLASS vs OBJECT ---------------- */
{
  const s = slide();
  header(s, "Class vs Object");
  card(s,0.6,1.9,6.0,4.3,WHITE);
  badge(s,0.9,2.15,0.7,TEAL,"C");
  s.addText("Class = the blueprint",{x:1.75,y:2.2,w:4.3,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:TEAL});
  s.addText("A template that describes what every object of this kind HAS and DOES. Written once.",
    {x:1.0,y:3.0,w:5.2,h:1.3,fontFace:BODY,fontSize:15,color:MUTE,valign:"top"});
  s.addText("e.g. the design plan for a house",{x:1.0,y:4.4,w:5.2,h:0.5,fontFace:BODY,fontSize:14,italic:true,color:INK});
  card(s,6.95,1.9,5.8,4.3,CARD);
  badge(s,7.25,2.15,0.7,AMBER,"O",DARK);
  s.addText("Object = the real thing",{x:8.1,y:2.2,w:4.3,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:AMBER});
  s.addText("An actual item built from the blueprint. You can make MANY objects from one class.",
    {x:7.35,y:3.0,w:5.1,h:1.3,fontFace:BODY,fontSize:15,color:MUTE,valign:"top"});
  s.addText("e.g. the actual houses built from the plan",{x:7.35,y:4.4,w:5.1,h:0.5,fontFace:BODY,fontSize:14,italic:true,color:INK});
  s.addText("One blueprint → many houses.  One class → many objects.",
    {x:0.6,y:5.5,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,bold:true,color:TEAL,align:"center"});
  s.addNotes("The single most important distinction today. Class = blueprint (the design); object = the built thing. Other analogies: cookie cutter vs cookies, recipe vs dishes. One class can produce many objects, each with its own data. Repeat 'one class, many objects' until it sticks.");
}

/* ---------------- 8 — DEFINING A CLASS ---------------- */
{
  const s = slide();
  header(s, "Defining a Class");
  code(s,0.6,1.9,7.0,3.6,[
    {text:"class Dog {",options:{color:"E8F4F6",breakLine:true}},
    {text:"public:",options:{color:"7FD4E0",breakLine:true}},
    {text:"    string name;   ",options:{color:"F4C77B"}},{text:"// attribute",options:{color:"6F9BB0",breakLine:true}},
    {text:"    void bark() {   ",options:{color:"E8F4F6"}},{text:"// method",options:{color:"6F9BB0",breakLine:true}},
    {text:"        cout << name << \" says Woof!\";",options:{color:"E8F4F6",breakLine:true}},
    {text:"    }",options:{color:"E8F4F6",breakLine:true}},
    {text:"};",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,7.75,1.9,5.0,3.6,CARD);
  s.addText("Two kinds of members",{x:8.05,y:2.1,w:4.5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"Attributes  ",options:{fontFace:BODY,bold:true,color:TEAL,fontSize:14}},
    {text:"— the data (name)\n\n",options:{fontSize:13.5,color:MUTE,breakLine:true}},
    {text:"Methods  ",options:{fontFace:BODY,bold:true,color:AMBER,fontSize:14}},
    {text:"— the actions (bark)\n\n",options:{fontSize:13.5,color:MUTE,breakLine:true}},
    {text:"public: lets us use them from outside (more on this later).",options:{fontSize:12.5,italic:true,color:MUTE}},
  ],{x:8.05,y:2.55,w:4.5,h:2.9,fontFace:BODY,valign:"top"});
  s.addText("Like a struct, but it can also hold methods — actions the object can perform.",
    {x:0.6,y:5.7,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL});
  s.addNotes("A class is like a struct that ALSO holds functions (methods). Name the parts: attributes = data (name), methods = actions (bark). 'public:' just means 'usable from outside' — promise them the full story in the encapsulation week; don't dwell. Note the ; after the closing } like structs.");
}

/* ---------------- 9 — ATTRIBUTES & METHODS ---------------- */
{
  const s = slide();
  header(s, "Attributes and Methods");
  // blueprint visual
  s.addShape("roundRect",{x:3.9,y:1.85,w:5.5,h:0.6,rectRadius:0.05,fill:{color:TEAL}});
  s.addText("class  Dog",{x:3.9,y:1.85,w:5.5,h:0.6,align:"center",valign:"middle",fontFace:BODY,fontSize:16,bold:true,color:WHITE});
  s.addShape("rect",{x:3.9,y:2.45,w:5.5,h:1.05,fill:{color:CARD},line:{color:LINEC,width:1}});
  s.addText([{text:"ATTRIBUTES (data)\n",options:{fontSize:12,bold:true,color:TEAL,breakLine:true,paraSpaceAfter:3}},{text:"string name;",options:{fontFace:MONO,fontSize:14,color:INK}}],{x:4.1,y:2.55,w:5.1,h:0.9,valign:"middle"});
  s.addShape("rect",{x:3.9,y:3.5,w:5.5,h:1.05,fill:{color:WHITE},line:{color:LINEC,width:1}});
  s.addText([{text:"METHODS (actions)\n",options:{fontSize:12,bold:true,color:AMBER,breakLine:true,paraSpaceAfter:3}},{text:"void bark();",options:{fontFace:MONO,fontSize:14,color:INK}}],{x:4.1,y:3.6,w:5.1,h:0.9,valign:"middle"});
  s.addText("Attributes = what the object HAS.   Methods = what the object can DO.",
    {x:0.6,y:5.1,w:12,h:0.5,fontFace:BODY,fontSize:16,italic:true,color:TEAL,align:"center"});
  s.addText("A method is just a function that lives inside the class and can use its attributes.",
    {x:0.6,y:5.7,w:12,h:0.5,fontFace:BODY,fontSize:14,color:MUTE,align:"center"});
  s.addNotes("Reinforce with the blueprint diagram: top = attributes (HAS), bottom = methods (DOES). Key link to Week 7: a method is a function that lives inside the class and can freely use the object's attributes (bark() uses name). That access to its own data is why methods live inside.");
}

/* ---------------- 10 — CREATING OBJECT ---------------- */
{
  const s = slide();
  header(s, "Making an Object and Using It");
  code(s,0.6,1.9,7.0,2.8,[
    {text:"Dog d;             ",options:{color:"F4C77B"}},{text:"// make an object",options:{color:"6F9BB0",breakLine:true}},
    {text:"d.name = \"Bantay\";  ",options:{color:"F4C77B"}},{text:"// set its data",options:{color:"6F9BB0",breakLine:true}},
    {text:"d.bark();           ",options:{color:"E8F4F6"}},{text:"// call its action",options:{color:"6F9BB0",breakLine:false}},
  ]);
  card(s,7.75,1.9,5.0,2.8,DARK);
  s.addText("Output",{x:8.05,y:2.1,w:4,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:SEA});
  s.addShape("rect",{x:8.05,y:2.55,w:4.4,h:1.5,fill:{color:"000000"}});
  s.addText("Bantay says Woof!",{x:8.25,y:2.7,w:4.0,h:1.2,fontFace:MONO,fontSize:14,color:"5AE68A",valign:"top"});
  s.addText("The same dot ( . ) reaches attributes (d.name) AND methods (d.bark()).",
    {x:0.6,y:5.0,w:12,h:0.5,fontFace:BODY,fontSize:16,italic:true,color:TEAL});
  s.addText("d is one Dog. Make another (Dog e;) and it has its own name — one class, many objects.",
    {x:0.6,y:5.6,w:12,h:0.5,fontFace:BODY,fontSize:14,color:MUTE});
  s.addNotes("Dog d; builds an object from the blueprint. The dot does everything: d.name for data, d.bark() for the action (note the () for a method). Make a second dog to prove each object has its own data. This ties the whole lesson together — live-code and run it.");
}

/* ---------------- 11 — WORKED: CIRCLE ---------------- */
{
  const s = slide();
  header(s, "Another Example — a Circle");
  code(s,0.6,1.8,7.7,4.4,[
    {text:"class Circle {",options:{color:"E8F4F6",breakLine:true}},
    {text:"public:",options:{color:"7FD4E0",breakLine:true}},
    {text:"    double radius;",options:{color:"F4C77B",breakLine:true}},
    {text:"    double area() {",options:{color:"E8F4F6",breakLine:true}},
    {text:"        return 3.1416 * radius * radius;",options:{color:"E8F4F6",breakLine:true}},
    {text:"    }",options:{color:"E8F4F6",breakLine:true}},
    {text:"};",options:{color:"E8F4F6",breakLine:true}},
    {text:"Circle c;  c.radius = 5;",options:{color:"F4C77B",breakLine:true}},
    {text:"cout << c.area();",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.5,1.8,4.25,2.0,DARK);
  s.addText("Output",{x:8.8,y:2.0,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:SEA});
  s.addShape("rect",{x:8.8,y:2.5,w:3.65,h:1.2,fill:{color:"000000"}});
  s.addText("78.54",{x:9.0,y:2.65,w:3.4,h:0.9,fontFace:MONO,fontSize:15,color:"5AE68A",valign:"top"});
  card(s,8.5,4.05,4.25,2.15,CARD);
  s.addText("Data + action",{x:8.8,y:4.2,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:AMBER});
  s.addText("radius is the data; area() is a method that USES that data to compute a result.",
    {x:8.8,y:4.6,w:3.65,h:1.5,fontFace:BODY,fontSize:13.5,color:MUTE,valign:"top"});
  s.addNotes("A second example so the pattern generalizes beyond dogs. area() is a method that uses the object's own radius to compute — showing methods work ON their attributes. c.radius = 5 → c.area() = 78.54. Point out this is exactly a struct plus a function inside.");
}

/* ---------------- 12 — STRUCT vs CLASS ---------------- */
{
  const s = slide();
  header(s, "Struct vs Class");
  card(s,0.6,1.9,6.0,4.3,WHITE);
  s.addText("struct",{x:0.95,y:2.15,w:5,h:0.5,fontFace:MONO,fontSize:19,bold:true,color:TEAL});
  s.addText(bullets([
    "Bundles data (fields).",
    "Great for simple records.",
    "Members are usable by default.",
  ],{fontSize:15,color:INK}),{x:0.95,y:2.75,w:5.1,h:2.4,valign:"top"});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("class",{x:7.3,y:2.15,w:5,h:0.5,fontFace:MONO,fontSize:19,bold:true,color:AMBER});
  s.addText(bullets([
    "Bundles data AND actions (methods).",
    "Used to model fuller \"things\".",
    "Members are hidden by default (we add public:).",
  ],{fontSize:15,color:INK}),{x:7.3,y:2.75,w:5.1,h:2.6,valign:"top"});
  s.addText("Rule of thumb: plain data → struct.  Data with behavior → class.",
    {x:0.6,y:5.5,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,bold:true,color:TEAL,align:"center"});
  s.addNotes("Keep it simple: struct = data-only records; class = data + behavior. Mention the one technical difference — struct members are public by default, class members private by default (why we write public:). Don't overteach; the practical rule of thumb is what matters. Full access control is the encapsulation week.");
}

/* ---------------- 13 — OBJECTS EVERYWHERE ---------------- */
{
  const s = slide();
  header(s, "Objects Are Everywhere");
  const items=[["Phone","brand · battery","call(), text()"],["Car","brand · speed","start(), stop()"],["Bank Account","balance · owner","deposit(), withdraw()"],["Student","name · grade","enroll(), study()"]];
  const cols=2, cw=5.9, ch=1.7, x0=0.6, y0=1.85, gx=0.35, gy=0.3;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    s.addText(it[0],{x:cx+0.35,y:cy+0.2,w:cw-0.6,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:TEAL});
    s.addText([{text:"has:  ",options:{bold:true,color:MUTE,fontSize:13}},{text:it[1],options:{color:INK,fontSize:13.5}}],{x:cx+0.35,y:cy+0.75,w:cw-0.6,h:0.4});
    s.addText([{text:"does:  ",options:{bold:true,color:AMBER,fontSize:13}},{text:it[2],options:{fontFace:MONO,color:INK,fontSize:13}}],{x:cx+0.35,y:cy+1.15,w:cw-0.6,h:0.4});
  });
  s.addNotes("Make it real: almost anything can be modeled as an object — properties (has) + abilities (does). Ask the class to invent one: a jeepney? a ML hero? Each gets attributes and methods. This 'model the world' framing is what makes OOP click and stick.");
}

/* ---------------- 14 — COMMON MISTAKES ---------------- */
{
  const s = slide();
  header(s, "Common Mistakes to Avoid");
  const rows=[["No ; after the class's }","End the class with  };"],["Forgot public: (can't access)","Add public: above the members"],["d.bark  without ( )","Call a method with ( ): d.bark()"],["Confusing class with object","Class = blueprint · object = the thing"]];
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
  s.addNotes("The missing ; (like structs) and the forgotten public: are the frequent ones — without public:, main() can't touch the members and the error is confusing. Methods need () to call. Keep reinforcing class-vs-object. Match a stuck student's bug to a row.");
}

/* ---------------- 15 — PREDICT ---------------- */
{
  const s = slide();
  header(s, "Predict the Output");
  s.addText("Read carefully. What prints?",{x:0.6,y:1.6,w:12,h:0.4,fontFace:BODY,fontSize:15,color:INK});
  code(s,0.6,2.1,6.3,3.4,[
    {text:"class Counter {",options:{color:"E8F4F6",breakLine:true}},
    {text:"public:",options:{color:"7FD4E0",breakLine:true}},
    {text:"    int count = 0;",options:{color:"F4C77B",breakLine:true}},
    {text:"    void add() { count++; }",options:{color:"E8F4F6",breakLine:true}},
    {text:"};",options:{color:"E8F4F6",breakLine:true}},
    {text:"Counter c;",options:{color:"F4C77B",breakLine:true}},
    {text:"c.add(); c.add(); c.add();",options:{color:"E8F4F6",breakLine:true}},
    {text:"cout << c.count;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,7.15,2.6,5.6,2.4,CARD);
  s.addText("Work it out",{x:7.45,y:2.8,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"count starts at 0.\n",options:{fontSize:15,color:INK,breakLine:true,paraSpaceAfter:5}},
    {text:"Each add() raises it by 1.\n",options:{fontSize:15,color:INK,breakLine:true,paraSpaceAfter:5}},
    {text:"Called 3 times → count is 3.",options:{fontSize:15,color:INK}},
  ],{x:7.45,y:3.25,w:5.1,h:1.6,fontFace:BODY,valign:"top"});
  card(s,0.6,5.7,12.15,0.75,CARD);
  s.addText([{text:"Answer:  ",options:{bold:true,color:TEAL,fontSize:15}},{text:"3   — the object remembers its own count between method calls.",options:{color:INK,fontSize:15}}],{x:1.0,y:5.7,w:11.4,h:0.75,valign:"middle",fontFace:BODY});
  s.addNotes("Cover the answer first. This shows the KEY OOP idea: the object holds state (count) that persists across method calls. add() three times → 3. Emphasize the object 'remembers' — its data lives on between calls, unlike a plain function's local variable. Reveal after they commit.");
}

/* ---------------- 16 — HANDS ON ---------------- */
{
  const s = slide();
  header(s, "Your Turn — Build a Class");
  card(s,0.6,1.85,6.05,4.5,WHITE);
  s.addText("Task",{x:0.95,y:2.1,w:5,h:0.45,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  s.addText(bullets([
    "Make a class Student with name and grade.",
    "Add a method showInfo() that prints them.",
    "Create an object, set its data.",
    "Call showInfo().",
  ],{fontSize:14.5}),{x:0.95,y:2.55,w:5.4,h:3.2,valign:"top"});
  card(s,6.85,1.85,5.9,4.5,CARD);
  s.addText("Starter",{x:7.2,y:2.05,w:5,h:0.45,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  code(s,7.2,2.55,5.25,3.6,[
    {text:"class Student {",options:{color:"E8F4F6",breakLine:true}},
    {text:"public:",options:{color:"7FD4E0",breakLine:true}},
    {text:"    string name;",options:{color:"F4C77B",breakLine:true}},
    {text:"    double grade;",options:{color:"F4C77B",breakLine:true}},
    {text:"    void showInfo() {",options:{color:"E8F4F6",breakLine:true}},
    {text:"        // cout << name << grade;",options:{color:"6F9BB0",breakLine:true}},
    {text:"    }",options:{color:"E8F4F6",breakLine:true}},
    {text:"};",options:{color:"E8F4F6",breakLine:false}},
  ]);
  s.addNotes("Hands-on in class; pair students without a PC. Watch for the missing ; after the class, forgotten public:, and calling showInfo without (). Fast finishers: add a second method (e.g. isPassing() returning grade >= 75) or make two Student objects.");
}

/* ---------------- 17 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Recap — What We Learned Today");
  const items=[
    ["OOP","programs built from objects"],
    ["Class","the blueprint / template"],
    ["Object","a real thing built from a class"],
    ["Attributes","the data (what it HAS)"],
    ["Methods","the actions (what it DOES)"],
    ["Dot ( . )","reach data and call methods"],
  ];
  const cols=2, cw=5.9, ch=1.3, x0=0.6, y0=1.75, gx=0.35, gy=0.28;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.28,cy+0.35,0.6,SEA,"✓");
    s.addText(it[0],{x:cx+1.05,y:cy+0.15,w:cw-1.2,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:INK});
    s.addText(it[1],{x:cx+1.05,y:cy+0.66,w:cw-1.2,h:0.55,fontFace:BODY,fontSize:12.5,color:MUTE});
  });
  s.addNotes("Recap by asking. The one-line takeaway: a class is a blueprint that bundles data (attributes) and actions (methods); an object is a real thing made from it. Praise them — OOP is how most modern software is built, and they now understand its core idea.");
}

/* ---------------- 18 — CHECKPOINT + REVIEW ---------------- */
{
  const s = slide();
  header(s, "Review & Think Deeper");
  card(s,0.6,1.6,12.15,1.15,CARD);
  badge(s,0.9,1.85,0.65,AMBER,"?",DARK);
  s.addText([
    {text:"Checkpoint:  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"What is the difference between a class and an object?",options:{color:INK,fontSize:16}},
  ],{x:1.75,y:1.6,w:10.7,h:1.15,fontFace:BODY,valign:"middle"});
  s.addText("Think deeper — discuss with a seatmate:",{x:0.7,y:2.95,w:11,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:MUTE});
  const qs=[
    "What is the difference between an attribute and a method?",
    "How is a class like a blueprint and an object like a house?",
    "How is a class different from a struct?",
    "Pick a real thing (a jeepney, a phone). List 2 attributes and 2 methods.",
    "Why is it useful to keep data and its actions together in one unit?",
  ];
  card(s,0.6,3.4,12.15,3.15,WHITE);
  s.addText(qs.map((q,i)=>({text:q,options:{bullet:{indent:20},breakLine:i!==qs.length-1,paraSpaceAfter:10,fontFace:BODY,fontSize:15,color:INK}})),
    {x:1.0,y:3.65,w:11.4,h:2.7,valign:"top"});
  s.addNotes("Checkpoint first (class = blueprint/template; object = an instance made from it). Q4 (model a real thing) is the concept-in-action check — great for participation. Q5 previews why encapsulation matters. Accept plain-English reasoning; this is CLO 1 understanding, not syntax.");
}

/* ---------------- 19 — NEXT WEEK PRIMER ---------------- */
{
  const s = slide(true);
  s.addText("See You Next Week!",{x:0.8,y:1.4,w:11.7,h:0.9,fontFace:HEAD,fontSize:40,bold:true,color:WHITE});
  s.addText("Week 15 — Constructors",{x:0.82,y:2.5,w:11.7,h:0.6,fontFace:BODY,fontSize:22,color:SEA});
  s.addText("We'll set up an object's starting data the moment it's created.",
    {x:0.82,y:3.2,w:11.5,h:0.6,fontFace:BODY,fontSize:16,italic:true,color:"CFE9EC"});
  card(s,0.8,4.2,11.7,2.1,"0C384A");
  s.addText("Think about this before next week:",{x:1.1,y:4.4,w:11,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"Right now we make a Dog, then set d.name on a separate line. Easy to forget, and the dog has no name until then.\n",options:{fontSize:15,color:"E8F4F6",breakLine:true,paraSpaceAfter:8}},
    {text:"What if an object could set up its own starting values automatically, the instant it's born?",options:{fontSize:15,italic:true,color:"9FD9DD"}},
  ],{x:1.1,y:4.85,w:11.2,h:1.3,fontFace:BODY,valign:"top"});
  s.addNotes("End on curiosity, no home coding. The scenario previews constructors: special methods that run automatically when an object is created, setting up its initial data — so you can't forget to initialize. Natural next step after classes. Leave them intrigued.");
}

p.writeFile({ fileName: "/sessions/magical-cool-shannon/mnt/outputs/Week14_OOP_Classes_and_Objects.pptx" }).then(f=>console.log("WROTE", f, "slides:", n));
