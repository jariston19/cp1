const pptxgen = require("pptxgenjs");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "ITC 12";
p.title = "Computer Programming 1 - Week 16";

const DARK = "04293A", TEAL = "046E8F", SEA = "0F9D9D", AMBER = "F4A81D";
const INK = "1F3540", MUTE = "6A7C84", WHITE = "FFFFFF";
const CARD = "F2F8F9", LINEC = "D8E6EA", CODEBG = "062A3A", RED = "C0392B", REDBG = "FBEEEC", REDINK = "92392B", GREEN = "1E7B4F";
const HEAD = "Cambria", BODY = "Calibri", MONO = "Courier New";
const WK = "W16";

let n = 0;
function slide(dark) {
  n++;
  const s = p.addSlide();
  s.background = { color: dark ? DARK : WHITE };
  if (!dark) {
    s.addText("ITC 12 · Computer Programming 1 · Week 16", { x:0.5, y:7.08, w:8, h:0.3, fontFace:BODY, fontSize:9, color:MUTE });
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
  s.addText("Encapsulation", { x:0.8, y:2.05, w:11.7, h:1.3, fontFace:HEAD, fontSize:48, bold:true, color:WHITE });
  s.addText("Week 16 — Protecting data, and a first look at the four pillars of OOP",
    { x:0.82, y:3.45, w:11.9, h:0.6, fontFace:BODY, fontSize:18, italic:true, color:"CFE9EC" });
  badge(s, 0.85, 4.65, 0.55, AMBER, "16", DARK);
  s.addText("Hide what's delicate; expose only safe ways to use it.",
    { x:1.55, y:4.65, w:10.8, h:0.55, fontFace:BODY, fontSize:15, color:"9FD9DD", valign:"middle" });
  s.addText("Southland College · School of Engineering, Computer Studies and Architecture",
    { x:0.82, y:6.6, w:11.7, h:0.4, fontFace:BODY, fontSize:12, color:"7FB6BC" });
  s.addNotes("INSTRUCTOR NOTE (cohort): This closes our OOP intro. Encapsulation is the week's real topic (CLO 2 — maintainable code). The last section is a PREVIEW of all four OOP pillars — inheritance, polymorphism, abstraction — kept conceptual on purpose, because students take a full OOP subject in second year. Open with the bank-account scenario from last week: a balance shouldn't be changeable to any random value from outside.");
}

/* ---------------- 2 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Last Meeting — Quick Recap");
  const items=[
    ["Class / Object","blueprint and the real thing"],
    ["Attributes / Methods","data and actions"],
    ["Constructor","auto setup when created"],
    ["this->","tell attribute from parameter"],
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
    {text:"Should anyone be able to set a bank account's balance to any number they like? How can a class protect its own data?",options:{color:INK,fontSize:16}},
  ],{x:1.85,y:4.95,w:10.6,h:1.4,fontFace:BODY,valign:"middle"});
  s.addNotes("Recall the OOP pieces. The bank warm-up surfaces the need: some data is too important to leave open. Encapsulation is how a class guards it — the topic that finally explains the public: we've been writing.");
}

/* ---------------- 3 — OBJECTIVES ---------------- */
{
  const s = slide();
  header(s, "Today's Learning Objectives");
  card(s,0.6,1.7,7.7,4.9,WHITE);
  s.addText("By the end of this meeting, you will be able to:", {x:0.95,y:1.95,w:7,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  const objs=[
    "Explain what encapsulation is and why it protects data.",
    "Use the public and private access specifiers.",
    "Hide data with private and expose safe public methods.",
    "Explain why encapsulation makes programs maintainable.",
    "Name the four pillars of OOP (a preview for next year).",
  ];
  s.addText(bullets(objs,{fontSize:15,color:INK,paraSpaceAfter:11}), {x:0.95,y:2.5,w:7,h:3.9,valign:"top"});
  card(s,8.6,1.7,4.2,4.9,CARD);
  s.addText("Curriculum Alignment",{x:8.9,y:1.95,w:3.6,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  badge(s,8.9,2.55,0.7,AMBER,"CLO 2",DARK);
  s.addText([
    {text:"CLO 2\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain the importance of encapsulation and access control in writing organized, maintainable programs.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:9.75,y:2.5,w:2.85,h:1.7,valign:"top",fontFace:BODY});
  s.addText([
    {text:"Week 16 ILO\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain the importance of encapsulation and access specifiers in writing organized, maintainable programs.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:8.9,y:4.4,w:3.7,h:2.0,valign:"top",fontFace:BODY});
  s.addNotes("Encapsulation is CLO 2 — the 'good habits / maintainable code' outcome. Objective 5 (name the four pillars) is a light preview only. Keep the encapsulation part solid, the pillars part conceptual.");
}

/* ---------------- 4 — THE PROBLEM ---------------- */
{
  const s = slide();
  header(s, "The Problem: Data Left Wide Open");
  card(s,0.6,1.9,6.0,4.3,REDBG);
  s.addText("Anyone can change it",{x:0.95,y:2.15,w:5,h:0.4,fontFace:BODY,fontSize:14.5,bold:true,color:RED});
  code(s,0.95,2.6,5.1,1.7,[
    {text:"account.balance = -9999;",options:{color:"F6A5A0",breakLine:true}},
    {text:"account.balance = 1000000;",options:{color:"F6A5A0",breakLine:true}},
    {text:"// no checks at all!",options:{color:"F6A5A0",breakLine:false}},
  ]);
  s.addText("If any code can set balance directly, one careless line corrupts the data — no rules, no safety.",
    {x:0.95,y:4.45,w:5.1,h:1.2,fontFace:BODY,fontSize:13.5,color:REDINK,valign:"top"});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("The idea",{x:7.3,y:2.15,w:5,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:TEAL});
  s.addText("What if the class HID its balance, and only allowed changes through safe methods that check the rules first?",
    {x:7.3,y:2.65,w:5.1,h:1.7,fontFace:BODY,fontSize:16,color:INK,valign:"top"});
  s.addText("That's encapsulation.",{x:7.3,y:4.45,w:5.1,h:0.6,fontFace:BODY,fontSize:18,bold:true,italic:true,color:AMBER});
  s.addNotes("Show the danger: open data can be set to anything (negative, absurd) with no checks. Encapsulation hides the data and routes every change through methods that enforce the rules. This is the motivation — protecting important data from careless or invalid changes.");
}

/* ---------------- 5 — DIVIDER: ENCAPSULATION ---------------- */
divider("Encapsulation", "01", "Hide the data, expose safe actions").addNotes(
  "Analogy: an ATM. You can't reach into the vault; you use buttons (deposit, withdraw) that follow the rules.");

/* ---------------- 6 — WHAT IS ENCAPSULATION ---------------- */
{
  const s = slide();
  header(s, "What is Encapsulation?");
  card(s,0.6,1.8,6.0,4.5,WHITE);
  s.addText("Encapsulation means keeping an object's data private and controlling access through public methods.",
    {x:0.95,y:2.1,w:5.3,h:1.6,fontFace:BODY,fontSize:18,color:INK,valign:"top"});
  s.addText("The object guards its own data. Outsiders must go through the methods it allows.",
    {x:0.95,y:3.8,w:5.3,h:1.3,fontFace:BODY,fontSize:16,color:MUTE,valign:"top"});
  card(s,6.95,1.8,5.8,4.5,CARD);
  s.addText("Analogy: an ATM",{x:7.3,y:2.05,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText("You never touch the cash vault directly. You press Deposit or Withdraw — buttons that check your PIN and balance first. The money (data) is protected; the buttons (methods) are the only way in.",
    {x:7.3,y:2.65,w:5.1,h:2.6,fontFace:BODY,fontSize:15,color:MUTE,valign:"top"});
  s.addNotes("Encapsulation = hide the data (private) + expose safe methods (public). The ATM is the perfect image: the vault is sealed; the only access is through buttons that enforce rules. The object protects its own state. This is the professional default for important data.");
}

/* ---------------- 7 — PUBLIC vs PRIVATE ---------------- */
{
  const s = slide();
  header(s, "public vs private");
  card(s,0.6,1.95,6.0,4.1,WHITE);
  s.addText("public",{x:0.95,y:2.2,w:5,h:0.5,fontFace:MONO,fontSize:19,bold:true,color:GREEN});
  s.addText("Usable from OUTSIDE the class.",{x:0.95,y:2.8,w:5.1,h:0.5,fontFace:BODY,fontSize:15,color:INK});
  s.addText(bullets(["The safe methods you offer","deposit(), withdraw(), getBalance()"],{fontSize:14.5,color:MUTE}),{x:0.95,y:3.35,w:5.1,h:1.8,valign:"top"});
  card(s,6.95,1.95,5.8,4.1,CARD);
  s.addText("private",{x:7.3,y:2.2,w:5,h:0.5,fontFace:MONO,fontSize:19,bold:true,color:RED});
  s.addText("Usable only INSIDE the class.",{x:7.3,y:2.8,w:5.1,h:0.5,fontFace:BODY,fontSize:15,color:INK});
  s.addText(bullets(["The delicate data you protect","balance, pin"],{fontSize:14.5,color:MUTE}),{x:7.3,y:3.35,w:5.1,h:1.8,valign:"top"});
  s.addText("This is what public: has meant all along — and private: hides members from the outside.",
    {x:0.6,y:5.4,w:12,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:TEAL,align:"center"});
  s.addNotes("Finally explain the public: from earlier weeks. public = reachable from main() and elsewhere; private = reachable only by the class's own methods. The usual pattern: data private, methods public. Note class members are private by DEFAULT (why we kept writing public:).");
}

/* ---------------- 8 — GETTERS/SETTERS ---------------- */
{
  const s = slide();
  header(s, "Private Data, Public Methods");
  code(s,0.6,1.85,7.6,4.1,[
    {text:"class Account {",options:{color:"E8F4F6",breakLine:true}},
    {text:"private:",options:{color:"F6A5A0",breakLine:true}},
    {text:"    double balance = 0;",options:{color:"F4C77B",breakLine:true}},
    {text:"public:",options:{color:"9FE0B0",breakLine:true}},
    {text:"    void deposit(double amt) {",options:{color:"E8F4F6",breakLine:true}},
    {text:"        if (amt > 0) balance += amt;",options:{color:"E8F4F6",breakLine:true}},
    {text:"    }",options:{color:"E8F4F6",breakLine:true}},
    {text:"    double getBalance() {",options:{color:"E8F4F6",breakLine:true}},
    {text:"        return balance;",options:{color:"F4C77B",breakLine:true}},
    {text:"    }",options:{color:"E8F4F6",breakLine:true}},
    {text:"};",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.35,1.85,4.4,4.1,CARD);
  s.addText("Controlled access",{x:8.65,y:2.05,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"balance is private — no direct edits.\n\n",options:{fontSize:14,color:INK,breakLine:true}},
    {text:"deposit() ",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:13.5}},
    {text:"checks the amount first (a \"setter\" with rules).\n\n",options:{fontSize:14,color:MUTE,breakLine:true}},
    {text:"getBalance() ",options:{fontFace:MONO,bold:true,color:TEAL,fontSize:13.5}},
    {text:"lets you READ it safely (a \"getter\").",options:{fontSize:14,color:MUTE}},
  ],{x:8.65,y:2.5,w:4.0,h:3.3,fontFace:BODY,valign:"top"});
  s.addNotes("The standard pattern: private data + public methods. deposit() is a 'setter' that validates before changing (rejects negatives). getBalance() is a 'getter' for safe reading. The class controls exactly how its data is touched. Live-code and show account.balance directly now fails — you must use the methods.");
}

/* ---------------- 9 — WHY IT MATTERS ---------------- */
{
  const s = slide();
  header(s, "Why Encapsulation Matters");
  const b=[
    ["Protects data","Invalid values (like a negative balance) get rejected.",TEAL],
    ["Enforces rules","Every change goes through checks you control.",SEA],
    ["Easier to maintain","Fix or change the rules in ONE place — the method.",AMBER],
    ["Simpler to use","Outsiders just call deposit(); the details stay hidden.",TEAL],
  ];
  const cols=2, cw=5.9, ch=1.75, x0=0.6, y0=1.9, gx=0.35, gy=0.3;
  b.forEach((r,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.35,cy+0.5,0.75,r[2],String(i+1),i===2?DARK:WHITE);
    s.addText(r[0],{x:cx+1.3,y:cy+0.3,w:cw-1.5,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:INK});
    s.addText(r[1],{x:cx+1.3,y:cy+0.82,w:cw-1.5,h:0.8,fontFace:BODY,fontSize:13.5,color:MUTE,valign:"top"});
  });
  s.addNotes("The CLO 2 payoff. Encapsulation makes code safer (bad data blocked), rule-driven (validation in one place), maintainable (change the rule once), and simpler (users don't see internals). Tie back to the functions week's readability/maintainability theme — same professional value.");
}

/* ---------------- 10 — DIVIDER: 4 PILLARS ---------------- */
divider("The Four Pillars of OOP", "02", "A quick tour — you'll go deeper in second year").addNotes(
  "PREVIEW ONLY. Students take a full OOP subject next year. Goal here: they can NAME the four pillars and grasp each idea with an everyday example. Keep it light and conceptual — no heavy syntax.");

/* ---------------- 11 — PILLARS OVERVIEW ---------------- */
{
  const s = slide();
  header(s, "OOP Stands on Four Pillars");
  const pil=[
    ["Encapsulation","Hide data, expose safe methods.","✓ covered today",TEAL],
    ["Abstraction","Show the essentials, hide the complexity.","preview",SEA],
    ["Inheritance","A class can build on another class.","preview",AMBER],
    ["Polymorphism","One action, many forms of behavior.","preview",TEAL],
  ];
  const cols=2, cw=5.9, ch=1.9, x0=0.6, y0=1.85, gx=0.35, gy=0.3;
  pil.forEach((r,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,i===0?CARD:WHITE);
    badge(s,cx+0.35,cy+0.6,0.75,r[3],String(i+1),i===1||i===3?WHITE:(i===2?DARK:WHITE));
    s.addText(r[0],{x:cx+1.3,y:cy+0.3,w:cw-1.5,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:INK});
    s.addText(r[1],{x:cx+1.3,y:cy+0.82,w:cw-1.5,h:0.6,fontFace:BODY,fontSize:13.5,color:MUTE,valign:"top"});
    s.addText(r[2],{x:cx+1.3,y:cy+1.42,w:cw-1.5,h:0.4,fontFace:BODY,fontSize:12,italic:true,bold:true,color:i===0?GREEN:AMBER});
  });
  s.addNotes("The map of OOP: four big ideas. We've done Encapsulation in depth. The next three slides give a one-idea taste of Abstraction, Inheritance, and Polymorphism. Have students just remember the four NAMES and a one-line meaning each — that's the goal for this intro course.");
}

/* ---------------- 12 — ABSTRACTION ---------------- */
{
  const s = slide();
  header(s, "Abstraction (Preview)");
  card(s,0.6,1.9,6.0,4.3,WHITE);
  s.addText("Abstraction = showing only what matters, hiding the messy details.",
    {x:0.95,y:2.15,w:5.3,h:1.3,fontFace:BODY,fontSize:18,color:INK,valign:"top"});
  s.addText("You use simple actions without needing to know how they work inside.",
    {x:0.95,y:3.45,w:5.3,h:1.3,fontFace:BODY,fontSize:15,color:MUTE,valign:"top"});
  s.addText("Close cousin of encapsulation: hiding complexity behind a simple surface.",
    {x:0.95,y:4.85,w:5.3,h:0.9,fontFace:BODY,fontSize:14,italic:true,color:TEAL,valign:"top"});
  card(s,6.95,1.9,5.8,4.3,CARD);
  s.addText("Analogy: driving a car",{x:7.3,y:2.15,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText("You press the brake to stop. You don't think about the hydraulics, pads, and pistons. The car shows you a simple pedal and hides the machinery. That's abstraction.",
    {x:7.3,y:2.75,w:5.1,h:2.5,fontFace:BODY,fontSize:15,color:MUTE,valign:"top"});
  s.addNotes("PREVIEW. Abstraction = expose a simple interface, hide the complexity. The car pedal: simple action, hidden machinery. It's the sibling of encapsulation (encapsulation hides DATA; abstraction hides COMPLEXITY). Keep it to the idea; full treatment is second-year.");
}

/* ---------------- 13 — INHERITANCE ---------------- */
{
  const s = slide();
  header(s, "Inheritance (Preview)");
  card(s,0.6,1.85,6.0,4.4,WHITE);
  s.addText("Inheritance = a new class builds on an existing one, reusing its data and methods.",
    {x:0.95,y:2.1,w:5.3,h:1.5,fontFace:BODY,fontSize:18,color:INK,valign:"top"});
  s.addText("Analogy: a child inherits traits from a parent — and adds their own.",
    {x:0.95,y:3.65,w:5.3,h:1.0,fontFace:BODY,fontSize:15,italic:true,color:TEAL,valign:"top"});
  s.addText("\"A Dog is-an Animal.\"",{x:0.95,y:4.75,w:5.3,h:0.5,fontFace:BODY,fontSize:15,bold:true,color:MUTE});
  code(s,6.95,1.95,5.8,3.0,[
    {text:"class Animal {",options:{color:"E8F4F6",breakLine:true}},
    {text:"public: void eat() { ... }",options:{color:"E8F4F6",breakLine:true}},
    {text:"};",options:{color:"E8F4F6",breakLine:true}},
    {text:"class Dog : public Animal {",options:{color:"F4C77B",breakLine:true}},
    {text:"public: void bark() { ... }",options:{color:"E8F4F6",breakLine:true}},
    {text:"};",options:{color:"E8F4F6",breakLine:true}},
    {text:"Dog d;  d.eat();  d.bark();",options:{color:"9FE0B0",breakLine:false}},
  ]);
  s.addText("Dog gets eat() from Animal for free, and adds bark() of its own — no copying.",
    {x:6.95,y:5.15,w:5.8,h:0.9,fontFace:BODY,fontSize:13.5,italic:true,color:MUTE,valign:"top"});
  s.addNotes("PREVIEW. Inheritance = build a class on top of another. Dog inherits Animal's eat() and adds bark(). The 'is-a' test: a Dog is-an Animal, so inheritance fits. Benefit: reuse without copy-paste. Show the : public Animal syntax but don't drill it — second-year covers depth.");
}

/* ---------------- 14 — POLYMORPHISM ---------------- */
{
  const s = slide();
  header(s, "Polymorphism (Preview)");
  card(s,0.6,1.85,6.0,4.4,WHITE);
  s.addText("Polymorphism = \"many forms.\" The same action name behaves differently for different objects.",
    {x:0.95,y:2.1,w:5.3,h:1.6,fontFace:BODY,fontSize:18,color:INK,valign:"top"});
  s.addText("Analogy: press \"play\" — a song plays audio, a video plays motion. Same button, different result.",
    {x:0.95,y:3.75,w:5.3,h:1.2,fontFace:BODY,fontSize:15,italic:true,color:TEAL,valign:"top"});
  card(s,6.95,1.85,5.8,4.4,CARD);
  s.addText("Same call, different behavior",{x:7.3,y:2.1,w:5.2,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  const rows=[["Dog","makeSound()","\"Woof!\""],["Cat","makeSound()","\"Meow!\""],["Cow","makeSound()","\"Moo!\""]];
  rows.forEach((r,i)=>{
    const cy=2.7+i*0.95;
    s.addText(r[0],{x:7.4,y:cy,w:1.4,h:0.8,fontFace:BODY,fontSize:15,bold:true,color:INK,valign:"middle"});
    s.addText(r[1],{x:8.7,y:cy,w:2.2,h:0.8,fontFace:MONO,fontSize:13,color:TEAL,valign:"middle"});
    s.addText("→ "+r[2],{x:10.9,y:cy,w:1.7,h:0.8,fontFace:MONO,fontSize:13,color:MUTE,valign:"middle"});
  });
  s.addText("Call makeSound() on any animal — each responds in its own way.",{x:7.3,y:5.5,w:5.4,h:0.5,fontFace:BODY,fontSize:13,italic:true,color:MUTE});
  s.addNotes("PREVIEW. Polymorphism = one name, many behaviors. makeSound() on a Dog barks, on a Cat meows — same call, object-specific result. The 'play button' analogy (song vs video) lands well. Full mechanics (virtual functions, overriding) are second-year; here just the concept and a relatable example.");
}

/* ---------------- 15 — SECOND YEAR NOTE ---------------- */
{
  const s = slide();
  header(s, "That's Your OOP Foundation");
  card(s,0.6,1.9,12.15,2.0,CARD);
  s.addText("You can now name and explain all four pillars of OOP:",
    {x:1.0,y:2.05,w:11.4,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  s.addText([
    {text:"Encapsulation",options:{bold:true,color:INK,fontSize:15}},{text:" (hide data)   ·   ",options:{color:MUTE,fontSize:15}},
    {text:"Abstraction",options:{bold:true,color:INK,fontSize:15}},{text:" (hide complexity)   ·   ",options:{color:MUTE,fontSize:15}},
    {text:"Inheritance",options:{bold:true,color:INK,fontSize:15}},{text:" (build on a class)   ·   ",options:{color:MUTE,fontSize:15}},
    {text:"Polymorphism",options:{bold:true,color:INK,fontSize:15}},{text:" (one action, many forms)",options:{color:MUTE,fontSize:15}},
  ],{x:1.0,y:2.7,w:11.4,h:1.0,fontFace:BODY,valign:"top"});
  card(s,0.6,4.1,12.15,1.7,WHITE);
  badge(s,1.0,4.55,0.8,AMBER,"★",DARK);
  s.addText([
    {text:"Heads-up:  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"You'll study inheritance, polymorphism, and abstraction in depth in your second-year OOP subject. Today you just met them — that head start will make next year easier.",options:{color:INK,fontSize:16}},
  ],{x:2.0,y:4.1,w:10.4,h:1.7,fontFace:BODY,valign:"middle"});
  s.addNotes("Wrap the pillars tour. Reassure: they only needed to MEET these three; the deep dive is a whole subject next year. Encapsulation is the one they can actually DO now. This framing sets realistic expectations and builds confidence for second year.");
}

/* ---------------- 16 — COMMON MISTAKES ---------------- */
{
  const s = slide();
  header(s, "Common Mistakes (Encapsulation)");
  const rows=[["Making all data public","Keep delicate data private"],["No way to read private data","Add a getter method"],["Setter with no checks","Validate before changing (if amt > 0)"],["Forgetting public: for methods","Methods you call must be public"]];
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
  s.addNotes("Making everything public defeats the purpose. The pattern is: data private, plus getters to read and validating setters to change. Forgetting public: on a method you call from main() is the common compile error. Match a stuck student's bug to a row.");
}

/* ---------------- 17 — PREDICT ---------------- */
{
  const s = slide();
  header(s, "Predict the Output");
  code(s,0.6,2.0,7.4,3.4,[
    {text:"class Account {",options:{color:"E8F4F6",breakLine:true}},
    {text:"private: double bal = 0;",options:{color:"F4C77B",breakLine:true}},
    {text:"public:",options:{color:"9FE0B0",breakLine:true}},
    {text:"    void deposit(double a){",options:{color:"E8F4F6",breakLine:true}},
    {text:"        if (a > 0) bal += a; }",options:{color:"E8F4F6",breakLine:true}},
    {text:"    double get(){ return bal; }",options:{color:"E8F4F6",breakLine:true}},
    {text:"};",options:{color:"E8F4F6",breakLine:true}},
    {text:"Account x; x.deposit(500);",options:{color:"F4C77B",breakLine:true}},
    {text:"x.deposit(-999); cout << x.get();",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.25,2.0,4.5,3.4,CARD);
  s.addText("Work it out",{x:8.55,y:2.2,w:4,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"deposit(500) → bal = 500\n\n",options:{fontSize:14,color:INK,breakLine:true}},
    {text:"deposit(-999) → rejected (not > 0)\n\n",options:{fontSize:14,color:INK,breakLine:true}},
    {text:"bal stays 500",options:{fontSize:14,bold:true,color:GREEN}},
  ],{x:8.55,y:2.65,w:4.0,h:2.5,fontFace:BODY,valign:"top"});
  card(s,0.6,5.6,12.15,0.75,CARD);
  s.addText([{text:"Answer:  ",options:{bold:true,color:TEAL,fontSize:15}},{text:"500   — the validation blocked the negative deposit. That's encapsulation protecting the data.",options:{color:INK,fontSize:15}}],{x:1.0,y:5.6,w:11.4,h:0.75,valign:"middle",fontFace:BODY});
  s.addNotes("Cover the answer. deposit(500) works; deposit(-999) is rejected by the if-check, so bal stays 500. This SHOWS encapsulation doing its job — the setter's validation protected the data from a bad value. Reveal after they commit.");
}

/* ---------------- 18 — HANDS ON ---------------- */
{
  const s = slide();
  header(s, "Your Turn — Safe Account");
  card(s,0.6,1.85,6.05,4.5,WHITE);
  s.addText("Task",{x:0.95,y:2.1,w:5,h:0.45,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  s.addText(bullets([
    "Make a class Account with private balance.",
    "Add public deposit(amt) that checks amt > 0.",
    "Add public getBalance() to read it.",
    "Try depositing a valid and an invalid amount.",
  ],{fontSize:14.5}),{x:0.95,y:2.55,w:5.4,h:3.2,valign:"top"});
  card(s,6.85,1.85,5.9,4.5,CARD);
  s.addText("Starter",{x:7.2,y:2.05,w:5,h:0.45,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  code(s,7.2,2.55,5.25,3.6,[
    {text:"class Account {",options:{color:"E8F4F6",breakLine:true}},
    {text:"private:",options:{color:"F6A5A0",breakLine:true}},
    {text:"    double balance = 0;",options:{color:"F4C77B",breakLine:true}},
    {text:"public:",options:{color:"9FE0B0",breakLine:true}},
    {text:"    void deposit(double amt){",options:{color:"E8F4F6",breakLine:true}},
    {text:"        // if (amt > 0) ...",options:{color:"6F9BB0",breakLine:true}},
    {text:"    }",options:{color:"E8F4F6",breakLine:false}},
  ]);
  s.addNotes("Hands-on in class; pair students without a PC. Watch for making balance public (defeats the point), and forgetting the validation check. Have them try account.balance = 5 directly and see it fail to compile — that's encapsulation working. Fast finishers: add withdraw() that checks for enough balance.");
}

/* ---------------- 19 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Recap — What We Learned Today");
  const items=[
    ["Encapsulation","hide data, expose safe methods"],
    ["private","data only the class can touch"],
    ["public","the safe methods you offer"],
    ["Getter / Setter","read and change with checks"],
    ["Why","protected, rule-driven, maintainable"],
    ["4 Pillars","Encap · Abstraction · Inherit · Poly"],
  ];
  const cols=2, cw=5.9, ch=1.3, x0=0.6, y0=1.75, gx=0.35, gy=0.28;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.28,cy+0.35,0.6,SEA,"✓");
    s.addText(it[0],{x:cx+1.05,y:cy+0.15,w:cw-1.2,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:INK});
    s.addText(it[1],{x:cx+1.05,y:cy+0.66,w:cw-1.2,h:0.55,fontFace:BODY,fontSize:12.5,color:MUTE});
  });
  s.addNotes("Recap by asking. Core: private data + public methods = a class that guards itself. Plus they can now name the four pillars. Praise them — they've completed a solid intro to OOP and have a real head start for second year.");
}

/* ---------------- 20 — CHECKPOINT + REVIEW ---------------- */
{
  const s = slide();
  header(s, "Review & Think Deeper");
  card(s,0.6,1.6,12.15,1.15,CARD);
  badge(s,0.9,1.85,0.65,AMBER,"?",DARK);
  s.addText([
    {text:"Checkpoint:  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"What is the difference between public and private, and why keep data private?",options:{color:INK,fontSize:16}},
  ],{x:1.75,y:1.6,w:10.7,h:1.15,fontFace:BODY,valign:"middle"});
  s.addText("Think deeper — discuss with a seatmate:",{x:0.7,y:2.95,w:11,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:MUTE});
  const qs=[
    "Why is a validating deposit() safer than setting balance directly?",
    "How does encapsulation make a program easier to maintain?",
    "In your own words, what are the four pillars of OOP?",
    "Give a real object and one piece of data it should keep private.",
    "How is abstraction (car pedal) similar to encapsulation?",
  ];
  card(s,0.6,3.4,12.15,3.15,WHITE);
  s.addText(qs.map((q,i)=>({text:q,options:{bullet:{indent:20},breakLine:i!==qs.length-1,paraSpaceAfter:10,fontFace:BODY,fontSize:15,color:INK}})),
    {x:1.0,y:3.65,w:11.4,h:2.7,valign:"top"});
  s.addNotes("Checkpoint first (public = usable outside, private = inside only; keep data private to protect it and control changes). Q1 and Q2 target CLO 2 (safety, maintainability). Q3 checks the pillars preview. Accept plain-English reasoning; this is understanding, not syntax.");
}

/* ---------------- 21 — NEXT WEEK PRIMER ---------------- */
{
  const s = slide(true);
  s.addText("See You Next Week!",{x:0.8,y:1.4,w:11.7,h:0.9,fontFace:HEAD,fontSize:40,bold:true,color:WHITE});
  s.addText("Week 17 — Intro to STL & Data Structures",{x:0.82,y:2.5,w:11.7,h:0.6,fontFace:BODY,fontSize:22,color:SEA});
  s.addText("Ready-made tools for storing and organizing data — without building them yourself.",
    {x:0.82,y:3.2,w:11.5,h:0.6,fontFace:BODY,fontSize:16,italic:true,color:"CFE9EC"});
  card(s,0.8,4.2,11.7,2.1,"0C384A");
  s.addText("Think about this before next week:",{x:1.1,y:4.4,w:11,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"An array is fixed in size — you must decide how many boxes up front. But a class list grows and shrinks as students enroll or drop.\n",options:{fontSize:15,color:"E8F4F6",breakLine:true,paraSpaceAfter:8}},
    {text:"What if C++ already gave you containers that can grow, shrink, and search — for free?",options:{fontSize:15,italic:true,color:"9FD9DD"}},
  ],{x:1.1,y:4.85,w:11.2,h:1.3,fontFace:BODY,valign:"top"});
  s.addNotes("End on curiosity, no home coding. The growing-class-list scenario previews the STL: ready-made containers (like vector) that resize themselves, plus tools to search and sort. It builds on arrays but removes the fixed-size pain. Final lecture week next. Leave them intrigued.");
}

p.writeFile({ fileName: "/sessions/magical-cool-shannon/mnt/outputs/Week16_Encapsulation.pptx" }).then(f=>console.log("WROTE", f, "slides:", n));
