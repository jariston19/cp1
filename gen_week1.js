const pptxgen = require("pptxgenjs");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
p.author = "ITC 12";
p.title = "Computer Programming 1 - Week 1";

// ---- Palette (friendly tech-teal) ----
const DARK = "04293A";   // deep teal-navy
const TEAL = "046E8F";   // primary
const SEA  = "0F9D9D";   // seafoam accent
const AMBER = "F4A81D";  // warm accent
const INK  = "1F3540";   // body text
const MUTE = "6A7C84";   // muted
const WHITE = "FFFFFF";
const CARD = "F2F8F9";   // light card tint
const LINEC = "D8E6EA";  // card border
const CODEBG = "062A3A";

const HEAD = "Cambria";
const BODY = "Calibri";
const MONO = "Courier New";

let n = 0;
function slide(dark) {
  n++;
  const s = p.addSlide();
  s.background = { color: dark ? DARK : WHITE };
  if (!dark) {
    s.addText("ITC 12 · Computer Programming 1 · Week 1", { x:0.5, y:7.08, w:8, h:0.3, fontFace:BODY, fontSize:9, color:MUTE });
    s.addText(String(n), { x:12.5, y:7.08, w:0.4, h:0.3, fontFace:BODY, fontSize:9, color:MUTE, align:"right" });
  }
  return s;
}
function header(s, title) {
  s.addText(title, { x:0.55, y:0.32, w:10.6, h:0.95, fontFace:HEAD, fontSize:29, bold:true, color:TEAL, valign:"middle" });
  s.addShape("ellipse", { x:12.15, y:0.45, w:0.75, h:0.75, fill:{color:SEA} });
  s.addText("W1", { x:12.15, y:0.45, w:0.75, h:0.75, align:"center", valign:"middle", fontSize:14, bold:true, color:WHITE, fontFace:BODY });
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

/* ---------------- SLIDE 1 — TITLE ---------------- */
{
  const s = slide(true);
  s.addText("COMPUTER PROGRAMMING 1", { x:0.8, y:1.5, w:11.7, h:0.6, fontFace:BODY, fontSize:18, color:SEA, charSpacing:3 });
  s.addText("Getting Started with C++", { x:0.8, y:2.1, w:11.7, h:1.3, fontFace:HEAD, fontSize:52, bold:true, color:WHITE });
  s.addText("Week 1 — Course Orientation · Introduction to C++ · Your First Program",
    { x:0.82, y:3.55, w:11.7, h:0.6, fontFace:BODY, fontSize:18, italic:true, color:"CFE9EC" });
  badge(s, 0.85, 4.7, 0.55, AMBER, "1", DARK);
  s.addText("No experience needed — we start from zero.  Wala tayong iiwan!",
    { x:1.55, y:4.7, w:10.5, h:0.55, fontFace:BODY, fontSize:15, color:"9FD9DD", valign:"middle" });
  s.addText("Southland College · School of Engineering, Computer Studies and Architecture",
    { x:0.82, y:6.6, w:11.7, h:0.4, fontFace:BODY, fontSize:12, color:"7FB6BC" });
  s.addNotes("Warm welcome. Say plainly: many of you have never written code, and that is completely fine. Today is about comfort, not mastery. Analogy to open with: 'Learning to program is like learning to cook. Today we just tour the kitchen and cook one very simple dish together.' Keep energy light and reassuring.");
}

/* ---------------- SLIDE 2 — TODAY'S AGENDA ---------------- */
{
  const s = slide();
  header(s, "What We'll Do Today");
  const items = [
    ["1","Orientation","How this class works, what to expect"],
    ["2","What is programming?","The big idea, in plain words"],
    ["3","Meet C++","The language we'll use all semester"],
    ["4","Meet Code::Blocks","The app where we write & run code"],
    ["5","Our first program","Write and run \"Hello, World!\" together"],
    ["6","Recap & questions","Check understanding, think deeper"],
  ];
  const cols=2, cw=5.85, ch=1.35, x0=0.6, y0=1.75, gx=0.35, gy=0.35;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch);
    badge(s,cx+0.3,cy+0.35,0.65,TEAL,it[0]);
    s.addText(it[1],{x:cx+1.15,y:cy+0.22,w:cw-1.3,h:0.45,fontFace:BODY,fontSize:18,bold:true,color:INK});
    s.addText(it[2],{x:cx+1.15,y:cy+0.68,w:cw-1.3,h:0.5,fontFace:BODY,fontSize:13,color:MUTE});
  });
  s.addNotes("Walk through the plan so students feel oriented — people relax when they know the map for the next 2 hours. Emphasize slide 5: 'By the end, every one of you will have run a real program.' Set the promise early.");
}

/* ---------------- SLIDE 3 — LEARNING OBJECTIVES ---------------- */
{
  const s = slide();
  header(s, "Today's Learning Objectives");
  card(s,0.6,1.7,7.7,4.9,WHITE);
  s.addText("By the end of this meeting, you will be able to:", {x:0.95,y:1.95,w:7,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:TEAL});
  const objs=[
    "Explain, in your own words, what a computer and a program are.",
    "Describe how a computer works using the Input → Process → Output model.",
    "Describe the basic structure of a simple C++ program.",
    "Explain how a program goes from typed code to a running result (write → compile → run).",
    "Identify the main parts of the Code::Blocks development environment.",
    "Write, compile, and run your first \"Hello, World!\" program.",
  ];
  s.addText(bullets(objs,{fontSize:15,color:INK,paraSpaceAfter:12}), {x:0.95,y:2.5,w:7,h:3.9,valign:"top"});
  // alignment panel
  card(s,8.6,1.7,4.2,4.9,CARD);
  s.addText("Curriculum Alignment",{x:8.9,y:1.95,w:3.6,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  badge(s,8.9,2.55,0.7,AMBER,"CLO 1",DARK);
  s.addText([
    {text:"CLO 1\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain fundamental computing concepts and the logical reasoning used in basic C++ programs.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:9.75,y:2.5,w:2.85,h:1.2,valign:"top",fontFace:BODY});
  s.addText([
    {text:"Week 1 ILO\n",options:{bold:true,fontSize:13,color:INK,breakLine:true}},
    {text:"Explain the basic structure of a C++ program, the program development process, and the features of the C++ development environment.",options:{fontSize:12,color:MUTE,breakLine:true}},
  ],{x:8.9,y:3.95,w:3.7,h:2.4,valign:"top",fontFace:BODY});
  s.addNotes("Read the objectives aloud slowly. Tell students these are the exact things the quiz and later exams check, so they know where to aim. Point to the alignment box: 'This lesson connects to Course Learning Outcome 1 — explaining the fundamentals.' Keeps the course feeling intentional, not random.");
}

/* ---------------- SLIDE 4 — HOW THIS CLASS WORKS ---------------- */
{
  const s = slide();
  header(s, "How This Class Works");
  const rows=[
    ["2","2 hours each week","A little theory, then lots of hands-on coding."],
    ["✓","No experience needed","We start from zero. Everyone begins here."],
    ["?","Questions are welcome","There are no \"bobo\" questions. Ask anytime."],
    ["★","We practice together","We type code as a class, step by step."],
  ];
  rows.forEach((r,i)=>{
    const cy=1.8+i*1.15;
    badge(s,0.7,cy,0.8,i%2?SEA:TEAL,r[0]);
    s.addText(r[1],{x:1.75,y:cy-0.02,w:4.6,h:0.5,fontFace:BODY,fontSize:19,bold:true,color:INK});
    s.addText(r[2],{x:1.75,y:cy+0.42,w:10.6,h:0.45,fontFace:BODY,fontSize:14,color:MUTE});
  });
  s.addNotes("This slide sets the emotional tone. The Taglish 'walang bobong tanong' line lands well — say it warmly. Analogy: 'Think of me as a driving instructor. I'm in the car with you; you won't crash alone.' Reassurance now prevents students from silently giving up in week 3.");
}

/* ---------------- SLIDE 5 — DIVIDER ---------------- */
divider("Computers & Programs", "01", "The big ideas before we touch any code").addNotes(
  "Transition. Ask the room first: 'In your own words — what do you think a computer actually is?' Take 2-3 answers before advancing. Starting with their ideas makes the definition stick.");

/* ---------------- NEW — WHAT IS A COMPUTER ---------------- */
{
  const s = slide();
  header(s, "First — What is a Computer?");
  card(s,0.6,1.75,6.0,4.8,WHITE);
  s.addText("A computer is a machine that follows instructions to turn data into useful results.",
    {x:0.95,y:2.05,w:5.3,h:1.3,fontFace:BODY,fontSize:19,color:INK,valign:"top"});
  s.addText([
    {text:"It is fast and never gets tired —\n",options:{fontSize:15,color:INK,breakLine:true,paraSpaceAfter:6}},
    {text:"but it has no mind of its own. It only does exactly what the program tells it.",options:{fontSize:15,color:MUTE}},
  ],{x:0.95,y:3.5,w:5.3,h:1.6,fontFace:BODY,valign:"top"});
  card(s,6.95,1.75,5.8,4.8,CARD);
  s.addText("Analogy: an obedient worker",{x:7.3,y:2.0,w:5,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:AMBER});
  s.addText("Picture a worker who follows your written steps perfectly and never complains — but also never guesses. If a step is missing or unclear, they simply stop and wait. That is a computer.",
    {x:7.3,y:2.65,w:5.1,h:3.4,fontFace:BODY,fontSize:15,color:MUTE,valign:"top"});
  s.addNotes("Tie forward to the recipe idea coming up: the computer is powerful but not smart. Emphasize 'never guesses' — this is why precise instructions matter and why errors happen. This cohort tested low on logical reasoning, so build this literal-machine mental model slowly and firmly; it prevents a lot of later confusion.");
}

/* ---------------- NEW — IPOS MODEL ---------------- */
{
  const s = slide();
  header(s, "How a Computer Works:  Input, Process, Output");
  s.addText("Almost everything a computer does follows three simple steps:",{x:0.6,y:1.62,w:12,h:0.5,fontFace:BODY,fontSize:16,color:INK});
  const steps=[["Input","Data we give it","keyboard, mouse, files"],["Process","It works on the data","following the program"],["Output","It shows a result","screen, printer, sound"]];
  steps.forEach((r,i)=>{
    const cx=0.6+i*4.15;
    card(s,cx,2.2,3.85,2.95,WHITE);
    badge(s,cx+1.5,2.5,0.85,[TEAL,SEA,AMBER][i],r[0][0],i===2?DARK:WHITE);
    s.addText(r[0],{x:cx+0.2,y:3.5,w:3.45,h:0.5,fontFace:BODY,fontSize:19,bold:true,color:INK,align:"center"});
    s.addText(r[1],{x:cx+0.3,y:4.08,w:3.25,h:0.5,fontFace:BODY,fontSize:14,color:INK,align:"center"});
    s.addText(r[2],{x:cx+0.3,y:4.55,w:3.25,h:0.5,fontFace:BODY,fontSize:12,italic:true,color:MUTE,align:"center"});
    if(i<2) s.addText("→",{x:cx+3.75,y:2.2,w:0.6,h:2.95,fontFace:BODY,fontSize:34,bold:true,color:AMBER,align:"center",valign:"middle"});
  });
  card(s,0.6,5.4,12.15,1.1,CARD);
  s.addText([
    {text:"Making juice:  ",options:{bold:true,color:TEAL,fontSize:15}},
    {text:"fruit (Input)  →  blend it (Process)  →  juice (Output).   ",options:{color:INK,fontSize:15}},
    {text:"Storage = the fridge that keeps it for later (that's the \"S\" in IPOS).",options:{italic:true,color:MUTE,fontSize:14}},
  ],{x:1.0,y:5.4,w:11.4,h:1.1,fontFace:BODY,valign:"middle"});
  s.addNotes("This is the single most important idea of the day — the frame for the WHOLE course. Every program = Input then Process then Output (add Storage and it's IPOS: the fridge that keeps data). Use the juice or recipe analogy, then have students name the I-P-O of everyday things: an ATM, a microwave, a vending machine. The diagnostics show 'identify inputs/processes/outputs' is exactly this cohort's weak spot, so drill it gently and often.");
}

/* ---------------- SLIDE 6 — WHAT IS A PROGRAM (recipe) ---------------- */
{
  const s = slide();
  header(s, "What is a Computer Program?");
  card(s,0.6,1.75,6.0,4.8,WHITE);
  s.addText("A program is a set of step-by-step instructions that tells a computer exactly what to do.",
    {x:0.95,y:2.05,w:5.3,h:1.1,fontFace:BODY,fontSize:19,color:INK,valign:"top"});
  s.addText([
    {text:"The computer is not smart on its own.\n",options:{fontSize:15,color:INK,breakLine:true,paraSpaceAfter:6}},
    {text:"It only follows the instructions we give — exactly, in order, without guessing.",options:{fontSize:15,color:MUTE}},
  ],{x:0.95,y:3.3,w:5.3,h:1.6,fontFace:BODY,valign:"top"});
  // recipe analogy card
  card(s,6.95,1.75,5.8,4.8,CARD);
  s.addText("Analogy: A Recipe",{x:7.3,y:2.0,w:5,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:AMBER});
  const recipe=[
    ["Ingredients","=","the data (numbers, words)"],
    ["Steps","=","the instructions (the code)"],
    ["Cooked dish","=","the output (the result)"],
  ];
  recipe.forEach((r,i)=>{
    const cy=2.65+i*1.1;
    s.addText(r[0],{x:7.3,y:cy,w:2.0,h:0.7,fontFace:BODY,fontSize:16,bold:true,color:INK,valign:"middle"});
    s.addText(r[1],{x:9.3,y:cy,w:0.4,h:0.7,fontFace:BODY,fontSize:18,bold:true,color:TEAL,align:"center",valign:"middle"});
    s.addText(r[2],{x:9.75,y:cy,w:2.8,h:0.7,fontFace:BODY,fontSize:14,color:MUTE,valign:"middle"});
  });
  s.addNotes("Lean fully on the recipe analogy — it recurs all semester. Key teaching point: a recipe must be in the RIGHT ORDER and be EXACT. Fry before you crack the egg and breakfast fails. Computers are the same: order and precision matter. This foreshadows why syntax errors happen.");
}

/* ---------------- SLIDE 7 — WHAT IS PROGRAMMING ---------------- */
{
  const s = slide();
  header(s, "So, What is Programming?");
  card(s,0.6,1.8,12.15,1.5,CARD);
  s.addText("Programming = writing those instructions in a language the computer understands.",
    {x:1.0,y:1.8,w:11.4,h:1.5,fontFace:BODY,fontSize:21,bold:true,color:INK,valign:"middle"});
  const steps=[["You","Think of the steps to solve a task"],["Code","Write those steps as instructions"],["Computer","Follows the steps and shows a result"]];
  steps.forEach((r,i)=>{
    const cx=0.6+i*4.15;
    card(s,cx,3.7,3.85,2.6,WHITE);
    badge(s,cx+0.35,4.0,0.75,[TEAL,SEA,AMBER][i],String(i+1),i===2?DARK:WHITE);
    s.addText(r[0],{x:cx+1.25,y:4.05,w:2.4,h:0.6,fontFace:BODY,fontSize:18,bold:true,color:INK,valign:"middle"});
    s.addText(r[1],{x:cx+0.35,y:4.95,w:3.15,h:1.2,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  });
  s.addNotes("Emphasize the hardest part is step 1 — THINKING clearly about the steps. The typing is the easy part. Analogy: giving directions to a stranger who follows them literally. If you say 'turn' but not 'left', they're stuck. Precision of thought first, code second.");
}

/* ---------------- SLIDE 8 — PROGRAMS ARE EVERYWHERE ---------------- */
{
  const s = slide();
  header(s, "Programs Are Everywhere");
  const items=[["Games","Mobile Legends, Minecraft"],["Phone apps","Messenger, GCash, Camera"],["Websites","Google, YouTube, Facebook"],["ATMs & POS","Bank machines, store counters"],["Cars & gadgets","Smart TVs, aircon, elevators"],["Systems","Windows, school enrollment"]];
  const cols=3, cw=3.85, ch=1.9, x0=0.6, y0=1.75, gx=0.3, gy=0.3;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.3,cy+0.3,0.6,[TEAL,SEA,AMBER][i%3],"●");
    s.addText(it[0],{x:cx+1.05,y:cy+0.28,w:cw-1.2,h:0.55,fontFace:BODY,fontSize:17,bold:true,color:INK});
    s.addText(it[1],{x:cx+0.3,y:cy+1.05,w:cw-0.55,h:0.7,fontFace:BODY,fontSize:13,color:MUTE,valign:"top"});
  });
  s.addNotes("Make it personal: ask 'How many of you opened an app before class today?' Every one did — so every one already used dozens of programs. Point: someone had to WRITE all of those. By the end of this course, they'll be on the writing side, even if in a small way.");
}

/* ---------------- SLIDE 9 — PROGRAMMING LANGUAGE ---------------- */
{
  const s = slide();
  header(s, "What is a Programming Language?");
  card(s,0.6,1.8,12.15,1.4,CARD);
  s.addText("A programming language is a special set of words and rules we use to write instructions a computer can follow.",
    {x:1.0,y:1.8,w:11.4,h:1.4,fontFace:BODY,fontSize:18,color:INK,valign:"middle"});
  card(s,0.6,3.5,5.95,3.0,WHITE);
  s.addText("Human languages",{x:0.95,y:3.75,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  s.addText(bullets(["English, Filipino, Bisaya…","We use them to talk to people","People can guess what we mean"]),{x:0.95,y:4.3,w:5.3,h:2,valign:"top"});
  card(s,6.8,3.5,5.95,3.0,WHITE);
  s.addText("Programming languages",{x:7.15,y:3.75,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText(bullets(["C++, Python, Java…","We use them to talk to computers","Computers CANNOT guess — be exact"]),{x:7.15,y:4.3,w:5.3,h:2,valign:"top"});
  s.addNotes("Core contrast: humans forgive vague speech; computers do not. If you text a friend 'meet u l8r', they understand. A computer needs perfect spelling and structure. This is why a single missing semicolon can stop a program — set that expectation gently now so errors feel normal, not scary.");
}

/* ---------------- SLIDE 10 — WHY C++ ---------------- */
{
  const s = slide();
  header(s, "Why C++?");
  card(s,0.6,1.75,6.0,4.8,WHITE);
  s.addText("C++ is one of the most widely used languages in the world.",{x:0.95,y:2.0,w:5.3,h:0.9,fontFace:BODY,fontSize:18,bold:true,color:INK});
  s.addText("Used to build:",{x:0.95,y:2.95,w:5,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  s.addText(bullets(["Games and game engines","Operating systems & browsers","Banking and business software","Devices: cars, robots, appliances"]),{x:0.95,y:3.4,w:5.3,h:3,valign:"top"});
  card(s,6.95,1.75,5.8,4.8,CARD);
  s.addText("Why learn it first?",{x:7.3,y:2.0,w:5,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText(bullets([
    "It teaches how computers really work.",
    "The concepts transfer to other languages.",
    "It's strict — that builds good habits.",
    "It's powerful and fast.",
  ],{color:INK}),{x:7.3,y:2.6,w:5.1,h:3.6,valign:"top"});
  s.addNotes("Reassure: yes, C++ is strict, and that is actually GOOD for learning. Analogy: strict driving school. It feels harder at first, but you come out a careful, capable driver. The discipline C++ demands makes every later language feel easy.");
}

/* ---------------- SLIDE 11 — DIVIDER ---------------- */
divider("How a Program Runs", "02", "From the words you type to a result on screen").addNotes(
  "Transition. Pose the hook: 'When you type code, the computer can't actually read C++ directly. So how does it run?' Let curiosity build before the answer on the next slides.");

/* ---------------- SLIDE 12 — WRITE COMPILE RUN ---------------- */
{
  const s = slide();
  header(s, "The Journey: Write → Compile → Run");
  const steps=[["Write","You type C++ code in the editor.","(this is the source code)"],["Compile","The compiler translates it into computer language.","(checks for errors too)"],["Run","The computer follows the instructions.","(you see the output!)"]];
  steps.forEach((r,i)=>{
    const cx=0.6+i*4.15;
    card(s,cx,2.0,3.85,3.6,WHITE);
    badge(s,cx+1.5,2.3,0.85,[TEAL,SEA,AMBER][i],String(i+1),i===2?DARK:WHITE);
    s.addText(r[0],{x:cx+0.2,y:3.35,w:3.45,h:0.5,fontFace:BODY,fontSize:20,bold:true,color:INK,align:"center"});
    s.addText(r[1],{x:cx+0.3,y:3.95,w:3.25,h:1.1,fontFace:BODY,fontSize:14,color:MUTE,align:"center",valign:"top"});
    s.addText(r[2],{x:cx+0.3,y:5.05,w:3.25,h:0.5,fontFace:BODY,fontSize:12,italic:true,color:TEAL,align:"center"});
    if(i<2) s.addText("→",{x:cx+3.75,y:2.0,w:0.6,h:3.6,fontFace:BODY,fontSize:34,bold:true,color:AMBER,align:"center",valign:"middle"});
  });
  s.addText("Good news: in Code::Blocks, one button does Compile AND Run together.",{x:0.6,y:6.05,w:12.15,h:0.5,fontFace:BODY,fontSize:15,italic:true,color:MUTE,align:"center"});
  s.addNotes("This is the mental model for the whole semester. Analogy: writing a letter in Filipino for a friend who only reads English. You write it (source code), a translator converts it (compiler), then your friend reads and acts on it (run). Repeat this 3-step phrase often so it becomes second nature.");
}

/* ---------------- SLIDE 13 — SOURCE CODE ---------------- */
{
  const s = slide();
  header(s, "Source Code — What We Type");
  s.addText("Source code is the set of C++ instructions we write. We save it in a file ending in .cpp",
    {x:0.6,y:1.75,w:12.15,h:0.8,fontFace:BODY,fontSize:17,color:INK,valign:"top"});
  code(s,0.6,2.7,7.4,3.4,[
    {text:"#include <iostream>",options:{color:"7FD4E0",breakLine:true}},
    {text:"using namespace std;",options:{color:"7FD4E0",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"int main() {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << \"Hello, World!\";",options:{color:"F4C77B",breakLine:true}},
    {text:"    return 0;",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.3,2.7,4.45,3.4,CARD);
  s.addText("Notice…",{x:8.6,y:2.9,w:4,h:0.4,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  s.addText(bullets(["It looks like English + symbols","Every detail matters","It's just plain text — no magic"],{fontSize:14}),{x:8.6,y:3.4,w:4,h:2.5,valign:"top"});
  s.addNotes("Show them real code early so it stops being mysterious. Say: 'Don't worry about understanding every symbol yet — we'll take it apart line by line.' Point out it's just text you type, like typing in a notes app. Demystifying reduces fear.");
}

/* ---------------- SLIDE 14 — COMPILER ---------------- */
{
  const s = slide();
  header(s, "The Compiler — Our Translator");
  card(s,0.6,1.8,7.6,4.7,WHITE);
  s.addText("The compiler is a program that translates your C++ code into machine language — the 1s and 0s the computer actually runs.",
    {x:0.95,y:2.1,w:6.9,h:1.6,fontFace:BODY,fontSize:18,color:INK,valign:"top"});
  s.addText("It also checks your code. If something is written wrong, it stops and shows an error message.",
    {x:0.95,y:3.8,w:6.9,h:1.4,fontFace:BODY,fontSize:15,color:MUTE,valign:"top"});
  s.addText("An error is not failure — it's the compiler helping you fix a typo.",
    {x:0.95,y:5.3,w:6.9,h:0.9,fontFace:BODY,fontSize:15,italic:true,bold:true,color:TEAL,valign:"top"});
  card(s,8.45,1.8,4.3,4.7,CARD);
  s.addText("Analogy",{x:8.75,y:2.05,w:3.7,h:0.4,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  s.addText([
    {text:"A strict language teacher.\n\n",options:{fontSize:15,bold:true,color:INK,breakLine:true}},
    {text:"They translate your sentence — but first they correct every grammar mistake and won't continue until it's right.",options:{fontSize:14,color:MUTE}},
  ],{x:8.75,y:2.6,w:3.7,h:3.6,fontFace:BODY,valign:"top"});
  s.addNotes("Reframe errors positively NOW — this is the single biggest morale factor for beginners. Tell them: professional programmers see errors hundreds of times a day. An error message is the computer pointing at the exact spot to fix. Celebrate the first error the class gets today.");
}

/* ---------------- SLIDE 15 — GLOSSARY ---------------- */
{
  const s = slide();
  header(s, "Words We'll Keep Using");
  const terms=[["Program","Instructions the computer follows"],["Source code","The C++ text we write (.cpp)"],["Compiler","Translates code into machine language"],["IDE","The app where we write & run code"],["Syntax","The grammar rules of C++"],["Bug","A mistake in the code we need to fix"]];
  const cols=2, cw=5.9, ch=1.35, x0=0.6, y0=1.75, gx=0.35, gy=0.28;
  terms.forEach((t,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    s.addText(t[0],{x:cx+0.3,y:cy+0.15,w:cw-0.6,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:TEAL});
    s.addText(t[1],{x:cx+0.3,y:cy+0.68,w:cw-0.6,h:0.55,fontFace:BODY,fontSize:14,color:MUTE});
  });
  s.addNotes("This is a reference slide — tell students it's okay to screenshot it. Quick call-and-response: say a term, they shout the meaning. Repetition here pays off because these six words appear in every future lesson.");
}

/* ---------------- SLIDE 16 — DIVIDER ---------------- */
divider("Meet Our Tools", "03", "Code::Blocks — where we'll write and run code").addNotes(
  "Transition to the practical part. From here on, have students open their laptops. If some don't have Code::Blocks installed, pair them with a classmate who does.");

/* ---------------- SLIDE 17 — WHAT IS AN IDE ---------------- */
{
  const s = slide();
  header(s, "What is an IDE?");
  card(s,0.6,1.8,7.6,4.6,WHITE);
  s.addText("IDE = Integrated Development Environment",{x:0.95,y:2.05,w:6.9,h:0.5,fontFace:BODY,fontSize:18,bold:true,color:INK});
  s.addText("One app that bundles everything we need to program:",{x:0.95,y:2.6,w:6.9,h:0.5,fontFace:BODY,fontSize:15,color:MUTE});
  s.addText(bullets(["A place to TYPE our code (editor)","A button to COMPILE it","A button to RUN it","A window that SHOWS errors & output"]),{x:0.95,y:3.15,w:6.9,h:3,valign:"top"});
  card(s,8.45,1.8,4.3,4.6,CARD);
  s.addText("Analogy: a kitchen",{x:8.75,y:2.05,w:3.7,h:0.4,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  s.addText("Instead of running around for a stove, knife, and sink in different rooms, the IDE puts every tool in one kitchen so you can cook without leaving your seat.",
    {x:8.75,y:2.6,w:3.7,h:3.6,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  s.addNotes("Our IDE is Code::Blocks. Analogy: an all-in-one kitchen where the stove, chopping board, and sink are all within reach. Without an IDE you'd juggle separate tools; the IDE keeps writing, translating, and running in one window. Keep it concrete.");
}

/* ---------------- SLIDE 18 — MEET CODE BLOCKS ---------------- */
{
  const s = slide();
  header(s, "Meet Code::Blocks");
  card(s,0.6,1.8,12.15,1.5,CARD);
  s.addText("Code::Blocks is a free IDE for C++. It's what we'll use in every class this semester.",
    {x:1.0,y:1.8,w:11.4,h:1.5,fontFace:BODY,fontSize:19,bold:true,color:INK,valign:"middle"});
  const facts=[["Free","No cost — download it at home too"],["Beginner-friendly","Simple, not overwhelming"],["Windows-ready","Runs on the lab computers"]];
  facts.forEach((f,i)=>{
    const cx=0.6+i*4.15;
    card(s,cx,3.65,3.85,2.5,WHITE);
    badge(s,cx+0.3,cy0(cx),0.7,[TEAL,SEA,AMBER][i],["₱0","👍","🖥"][i]? String(i+1):String(i+1), i===2?DARK:WHITE);
    s.addText(f[0],{x:cx+1.2,y:3.95,w:2.5,h:0.55,fontFace:BODY,fontSize:18,bold:true,color:INK,valign:"middle"});
    s.addText(f[1],{x:cx+0.3,y:4.85,w:3.25,h:1.1,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  });
  function cy0(){return 3.9;}
  s.addNotes("Important tip to say out loud: when you download, choose the installer that INCLUDES MinGW (the compiler) — usually named like 'codeblocks-XXmingw-setup.exe'. Without the compiler bundled, code won't run. Repeat this; it's the #1 setup mistake.");
}

/* ---------------- SLIDE 19 — CB WINDOW TOUR ---------------- */
{
  const s = slide();
  header(s, "The Code::Blocks Window");
  // mock window
  s.addShape("roundRect",{x:0.6,y:1.8,w:8.0,h:4.7,rectRadius:0.05,fill:{color:"0E3A4C"},line:{color:TEAL,width:1}});
  s.addShape("rect",{x:0.6,y:1.8,w:8.0,h:0.5,fill:{color:"07293A"}});
  s.addText("● ● ●   Code::Blocks",{x:0.8,y:1.8,w:6,h:0.5,fontFace:BODY,fontSize:12,color:"9FD9DD",valign:"middle"});
  s.addText([
    {text:"1  |  ",options:{color:"6F9BB0"}},{text:"#include <iostream>\n",options:{color:"9FE0EA",breakLine:true}},
    {text:"2  |  ",options:{color:"6F9BB0"}},{text:"using namespace std;\n",options:{color:"9FE0EA",breakLine:true}},
    {text:"3  |  \n",options:{color:"6F9BB0",breakLine:true}},
    {text:"4  |  ",options:{color:"6F9BB0"}},{text:"int main() {\n",options:{color:"E8F4F6",breakLine:true}},
    {text:"5  |  ",options:{color:"6F9BB0"}},{text:"    cout << \"Hello!\";\n",options:{color:"F4C77B",breakLine:true}},
    {text:"6  |  ",options:{color:"6F9BB0"}},{text:"    return 0;\n",options:{color:"E8F4F6",breakLine:true}},
    {text:"7  |  ",options:{color:"6F9BB0"}},{text:"}",options:{color:"E8F4F6"}},
  ],{x:0.9,y:2.5,w:7.4,h:2.7,fontFace:MONO,fontSize:13,valign:"top"});
  s.addShape("rect",{x:0.6,y:5.45,w:8.0,h:1.05,fill:{color:"041E2B"}});
  s.addText("Build log:  0 errors, 0 warnings — Build finished successfully.",{x:0.9,y:5.5,w:7.4,h:0.9,fontFace:MONO,fontSize:12,color:"8FE3B0",valign:"top"});
  // labels
  const labs=[["Editor","Where you type your code"],["Build toolbar","Buttons to compile & run"],["Logs / Output","Errors and results appear here"]];
  labs.forEach((l,i)=>{
    const cy=1.9+i*1.55;
    badge(s,8.9,cy,0.6,[TEAL,SEA,AMBER][i],String(i+1),i===2?DARK:WHITE);
    s.addText(l[0],{x:9.65,y:cy-0.05,w:3.4,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:INK});
    s.addText(l[1],{x:9.65,y:cy+0.42,w:3.4,h:0.8,fontFace:BODY,fontSize:13,color:MUTE,valign:"top"});
  });
  s.addNotes("Do a live tour on the projector if possible. Point to each area as you say its name. Students orient faster seeing the real window than hearing descriptions. The green 'Build finished successfully' message is the feeling we're chasing today.");
}

/* ---------------- SLIDE 20 — INSTALL STEPS ---------------- */
{
  const s = slide();
  header(s, "Installing Code::Blocks");
  const steps=[
    ["Download","Get the installer that includes MinGW (the compiler) — file name has \"mingw-setup\"."],
    ["Run installer","Double-click the file and click Next → Next → Install."],
    ["Open it","Launch Code::Blocks; if asked, choose GNU GCC Compiler as default."],
    ["Test","Create a new file and try the Hello program — that's next!"],
  ];
  steps.forEach((r,i)=>{
    const cy=1.75+i*1.18;
    badge(s,0.7,cy,0.8,TEAL,String(i+1));
    card(s,1.75,cy-0.02,10.9,1.0,i%2?CARD:WHITE);
    s.addText(r[0],{x:2.05,y:cy+0.02,w:2.6,h:0.95,fontFace:BODY,fontSize:17,bold:true,color:INK,valign:"middle"});
    s.addText(r[1],{x:4.7,y:cy+0.02,w:7.7,h:0.95,fontFace:BODY,fontSize:14,color:MUTE,valign:"middle"});
  });
  s.addText("No admin rights or slow laptop? An online compiler (e.g. onlinegdb.com) is our backup.",
    {x:0.7,y:6.5,w:12,h:0.4,fontFace:BODY,fontSize:13,italic:true,color:TEAL});
  s.addNotes("Walk the lab machines through this together if they aren't set up. Stress step 1 again — the MinGW-bundled installer. Mention the online-compiler backup so no student is blocked by a broken laptop; nobody should sit idle today.");
}

/* ---------------- SLIDE 21 — FIRST FILE ---------------- */
{
  const s = slide();
  header(s, "Creating Your First File");
  const steps=[
    "Open Code::Blocks.",
    "Click  File → New → Empty File.",
    "Type your code in the editor.",
    "Save as  hello.cpp  (File → Save, keep the .cpp).",
    "Press  Build and Run  (the green ▶ gear, or F9).",
  ];
  card(s,0.6,1.8,7.4,4.6,WHITE);
  s.addText(steps.map((t,i)=>({text:t,options:{bullet:{indent:16},breakLine:i!==steps.length-1,paraSpaceAfter:14,fontFace:BODY,fontSize:17,color:INK}})),
    {x:0.95,y:2.1,w:6.9,h:4,valign:"top"});
  card(s,8.25,1.8,4.5,4.6,CARD);
  s.addText("Remember",{x:8.55,y:2.05,w:4,h:0.4,fontFace:BODY,fontSize:16,bold:true,color:AMBER});
  s.addText(bullets(["The file MUST end in .cpp","One program per file for now","Save before you run","F9 = Build and Run"],{fontSize:14}),{x:8.55,y:2.55,w:3.9,h:3.5,valign:"top"});
  s.addNotes("Demonstrate this exact sequence on screen before students try it. The most common stumble is saving without the .cpp extension. Do it slowly; wait for the class to catch up at each step. Patience here saves confusion later.");
}

/* ---------------- SLIDE 22 — BUILD & RUN ---------------- */
{
  const s = slide();
  header(s, "The Magic Button: Build and Run");
  const cards=[["Build","Compiles your code. Checks for errors.","gear icon"],["Run","Starts the program. Shows a black output window.","play ▶ icon"],["Build and Run","Does BOTH at once — the one we'll use.","F9"]];
  cards.forEach((r,i)=>{
    const cx=0.6+i*4.15;
    card(s,cx,2.0,3.85,3.5,i===2?CARD:WHITE);
    badge(s,cx+1.42,2.35,1.0,[TEAL,SEA,AMBER][i],["⚙","▶","F9"][i],i===2?DARK:WHITE);
    s.addText(r[0],{x:cx+0.2,y:3.55,w:3.45,h:0.5,fontFace:BODY,fontSize:19,bold:true,color:INK,align:"center"});
    s.addText(r[1],{x:cx+0.3,y:4.15,w:3.25,h:1.2,fontFace:BODY,fontSize:13,color:MUTE,align:"center",valign:"top"});
  });
  s.addText("Shortcut to memorize:  press  F9  to Build and Run.",{x:0.6,y:5.9,w:12.15,h:0.5,fontFace:BODY,fontSize:16,bold:true,italic:true,color:TEAL,align:"center"});
  s.addNotes("Tell them F9 is the button they'll press hundreds of times this semester. Analogy: F9 is like pressing 'send' on a message — it packages everything and delivers the result. The black output window that pops up is where their program 'talks back'.");
}

/* ---------------- SLIDE 23 — DIVIDER ---------------- */
divider("Our First C++ Program", "04", "Hello, World! — the classic first program").addNotes(
  "The moment they've been waiting for. Build excitement: 'Every professional programmer's first program was almost exactly this. You're joining a tradition.'");

/* ---------------- SLIDE 24 — SKELETON ---------------- */
{
  const s = slide();
  header(s, "The Skeleton of a C++ Program");
  s.addText("Almost every simple C++ program has these parts, in this order:",{x:0.6,y:1.7,w:12,h:0.5,fontFace:BODY,fontSize:16,color:INK});
  const parts=[["#include <iostream>","Borrow tools we need (like cout)"],["using namespace std;","A shortcut so we can type less"],["int main() { }","The starting point — code goes inside { }"],["return 0;","Tells the computer: finished successfully"]];
  parts.forEach((r,i)=>{
    const cy=2.35+i*1.05;
    card(s,0.6,cy,6.5,0.9,CODEBG);
    s.addText(r[0],{x:0.85,y:cy,w:6.0,h:0.9,fontFace:MONO,fontSize:15,color:"F4C77B",valign:"middle"});
    s.addText("→",{x:7.2,y:cy,w:0.5,h:0.9,fontFace:BODY,fontSize:22,bold:true,color:AMBER,align:"center",valign:"middle"});
    s.addText(r[1],{x:7.8,y:cy,w:4.9,h:0.9,fontFace:BODY,fontSize:14,color:INK,valign:"middle"});
  });
  s.addNotes("Frame this as a 'skeleton' or 'template' — the same bones appear in nearly every program. Analogy: like a formal letter always has a greeting, body, and closing. Students can memorize this shape and just change what's inside main().");
}

/* ---------------- SLIDE 25 — HELLO WORLD ---------------- */
{
  const s = slide();
  header(s, "Hello, World!");
  code(s,0.6,1.8,7.6,4.0,[
    {text:"#include <iostream>",options:{color:"7FD4E0",breakLine:true}},
    {text:"using namespace std;",options:{color:"7FD4E0",breakLine:true}},
    {text:"",options:{breakLine:true}},
    {text:"int main() {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    cout << \"Hello, World!\";",options:{color:"F4C77B",breakLine:true}},
    {text:"    return 0;",options:{color:"E8F4F6",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,8.45,1.8,4.3,4.0,DARK);
  s.addText("Output",{x:8.75,y:2.0,w:3.7,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:SEA});
  s.addShape("rect",{x:8.75,y:2.5,w:3.7,h:2.9,fill:{color:"000000"}});
  s.addText("Hello, World!\n_",{x:8.95,y:2.65,w:3.3,h:2.6,fontFace:MONO,fontSize:15,color:"5AE68A",valign:"top"});
  s.addText("Type this exactly, then press F9.",{x:0.6,y:6.0,w:12,h:0.5,fontFace:BODY,fontSize:16,italic:true,bold:true,color:TEAL,align:"center"});
  s.addNotes("Live-code this with the class, letter by letter. Then everyone types it themselves. When the black window shows 'Hello, World!', pause and celebrate — clap, cheer. That first successful run is a genuine milestone; make it feel like one.");
}

/* ---------------- SLIDE 26 — LINE BY LINE 1 ---------------- */
{
  const s = slide();
  header(s, "Line by Line (1 of 3)");
  code(s,0.6,1.8,6.4,1.6,[
    {text:"#include <iostream>",options:{color:"7FD4E0",breakLine:true}},
    {text:"using namespace std;",options:{color:"7FD4E0",breakLine:false}},
  ]);
  card(s,0.6,3.7,6.1,2.7,WHITE);
  s.addText("#include <iostream>",{x:0.9,y:3.95,w:5.5,h:0.45,fontFace:MONO,fontSize:15,bold:true,color:TEAL});
  s.addText("Borrows a toolbox called iostream so we can do input/output — like using cout to print on screen.",{x:0.9,y:4.45,w:5.5,h:1.8,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  card(s,6.95,3.7,5.8,2.7,CARD);
  s.addText("using namespace std;",{x:7.25,y:3.95,w:5.2,h:0.45,fontFace:MONO,fontSize:15,bold:true,color:AMBER});
  s.addText("A shortcut. Without it we'd have to write std::cout every time. This lets us just write cout.",{x:7.25,y:4.45,w:5.2,h:1.8,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  s.addNotes("Analogy for #include: borrowing a friend's toolbox before starting a repair — you grab the tools you'll need first. iostream is the 'input/output toolbox'. For 'using namespace std', call it a nickname shortcut so we type less. Don't over-explain; keep it light this early.");
}

/* ---------------- SLIDE 27 — LINE BY LINE 2 ---------------- */
{
  const s = slide();
  header(s, "Line by Line (2 of 3)");
  code(s,0.6,1.8,6.8,1.6,[
    {text:"int main() {",options:{color:"E8F4F6",breakLine:true}},
    {text:"    ... your code ...",options:{color:"6F9BB0",breakLine:true}},
    {text:"}",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,0.6,3.7,12.15,2.7,WHITE);
  s.addText("int main() { }",{x:0.95,y:3.95,w:6,h:0.5,fontFace:MONO,fontSize:16,bold:true,color:TEAL});
  s.addText([
    {text:"This is the starting point of every program — like the ",options:{fontSize:15,color:INK}},
    {text:"\"START\" button",options:{fontSize:15,bold:true,color:AMBER}},
    {text:".\n",options:{breakLine:true}},
    {text:"When you run the program, the computer looks for main() and begins there.\n",options:{fontSize:15,color:INK,breakLine:true}},
    {text:"Everything between the curly braces { } is the code that runs.",options:{fontSize:15,color:INK}},
  ],{x:0.95,y:4.5,w:11.4,h:1.7,fontFace:BODY,valign:"top"});
  s.addNotes("main() is the entrance to the program. Analogy: the front door of a house — visitors always enter there. The curly braces { } are the walls holding the rooms (the code) inside. Emphasize braces come in pairs: every { needs a }.");
}

/* ---------------- SLIDE 28 — LINE BY LINE 3 ---------------- */
{
  const s = slide();
  header(s, "Line by Line (3 of 3)");
  code(s,0.6,1.8,7.2,1.6,[
    {text:"    cout << \"Hello, World!\";",options:{color:"F4C77B",breakLine:true}},
    {text:"    return 0;",options:{color:"E8F4F6",breakLine:false}},
  ]);
  card(s,0.6,3.7,6.1,2.7,WHITE);
  s.addText("cout << \"...\";",{x:0.9,y:3.95,w:5.5,h:0.45,fontFace:MONO,fontSize:15,bold:true,color:TEAL});
  s.addText("Prints on screen. cout means \"console out\". The << points where the text is going: OUT to the screen.",{x:0.9,y:4.45,w:5.5,h:1.9,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  card(s,6.95,3.7,5.8,2.7,CARD);
  s.addText("return 0;",{x:7.25,y:3.95,w:5.2,h:0.45,fontFace:MONO,fontSize:15,bold:true,color:AMBER});
  s.addText("Tells the computer the program finished with no problems. 0 means \"all good\".",{x:7.25,y:4.45,w:5.2,h:1.9,fontFace:BODY,fontSize:14,color:MUTE,valign:"top"});
  s.addNotes("For cout <<, use the arrow direction: the << 'sends' text out to the screen, like an arrow pointing at the monitor. Quotes wrap the exact words to show. return 0 is like signing off a report saying 'done, no errors'. Keep it friendly.");
}

/* ---------------- NEW — OUR PROGRAM AS IPO ---------------- */
{
  const s = slide();
  header(s, "Our First Program as  Input · Process · Output");
  s.addText("Remember Input → Process → Output? Let's map it to the program we just ran:",
    {x:0.6,y:1.62,w:12,h:0.5,fontFace:BODY,fontSize:16,color:INK});
  const rows=[
    ["I","Input","Nothing yet — we didn't ask the user for anything.",MUTE],
    ["P","Process","The computer prepares the text \"Hello, World!\".",INK],
    ["O","Output","cout shows the text on the screen.",INK],
  ];
  rows.forEach((r,i)=>{
    const cy=2.3+i*1.3;
    badge(s,0.7,cy,0.85,[MUTE,SEA,AMBER][i],r[0],i===2?DARK:WHITE);
    card(s,1.8,cy-0.05,10.9,1.1,i===0?WHITE:CARD);
    s.addText(r[1],{x:2.15,y:cy-0.05,w:2.3,h:1.1,fontFace:BODY,fontSize:17,bold:true,color:TEAL,valign:"middle"});
    s.addText(r[2],{x:4.5,y:cy-0.05,w:7.9,h:1.1,fontFace:BODY,fontSize:15,color:r[3],valign:"middle"});
  });
  s.addText("Soon our programs will take Input too — like asking for your name or a number.",
    {x:0.7,y:6.35,w:12,h:0.5,fontFace:BODY,fontSize:14,italic:true,color:TEAL});
  s.addNotes("Reinforce IPO with the real code they just ran. Point out this program has NO Input yet — that's coming (cin, in a couple weeks). For now it is Process then Output. Connecting the abstract model to the concrete program they typed makes both ideas stick, and quietly builds the 'identify inputs/processes/outputs' skill the diagnostics flagged as weak.");
}

/* ---------------- SLIDE 29 — RULES THAT MATTER ---------------- */
{
  const s = slide();
  header(s, "Small Rules That Matter A Lot");
  const rules=[["Semicolons ;","End most lines with ; — like a period ending a sentence."],["Case-sensitive","cout is correct; Cout or COUT will fail."],["Braces in pairs","Every { needs a matching }."],["Quotes in pairs","Text goes inside \" \" — open and close."]];
  const cols=2, cw=5.9, ch=1.7, x0=0.6, y0=1.8, gx=0.35, gy=0.35;
  rules.forEach((r,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,WHITE);
    badge(s,cx+0.3,cy+0.5,0.7,[TEAL,SEA,AMBER,TEAL][i],"!",i===2?DARK:WHITE);
    s.addText(r[0],{x:cx+1.2,y:cy+0.2,w:cw-1.4,h:0.5,fontFace:BODY,fontSize:17,bold:true,color:INK});
    s.addText(r[1],{x:cx+1.2,y:cy+0.72,w:cw-1.4,h:0.85,fontFace:BODY,fontSize:13.5,color:MUTE,valign:"top"});
  });
  s.addNotes("These four rules cause 90% of beginner errors. Frame the semicolon as a period ending a sentence — miss it and the 'sentence' runs on and confuses the compiler. Warn gently that capitalization matters: 'cout' and 'Cout' are different words to C++.");
}

/* ---------------- SLIDE 30 — COMMON MISTAKES ---------------- */
{
  const s = slide();
  header(s, "Common First-Day Mistakes");
  const rows=[["Missing ; at line end","Add ; at the end of the line"],["Cout instead of cout","Use lowercase: cout"],["Forgot closing } or \"","Add the matching } or \""],["Saved as .txt not .cpp","Re-save with the .cpp ending"]];
  s.addText("Wrong",{x:1.9,y:1.75,w:4.5,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:"C0392B"});
  s.addText("Fix",{x:8.1,y:1.75,w:4.5,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:TEAL});
  rows.forEach((r,i)=>{
    const cy=2.25+i*1.02;
    card(s,0.6,cy,6.1,0.85,"FBEEEC");
    s.addText(r[0],{x:0.95,y:cy,w:5.5,h:0.85,fontFace:BODY,fontSize:15,color:"92392B",valign:"middle"});
    s.addText("→",{x:6.75,y:cy,w:0.55,h:0.85,fontFace:BODY,fontSize:22,bold:true,color:AMBER,align:"center",valign:"middle"});
    card(s,7.35,cy,5.4,0.85,CARD);
    s.addText(r[1],{x:7.65,y:cy,w:4.8,h:0.85,fontFace:BODY,fontSize:15,color:INK,valign:"middle"});
  });
  s.addNotes("Normalize mistakes: put up this slide and say 'You WILL hit these today, and that's expected.' When a student's code fails, calmly match it to one of these rows. Teaching them to self-diagnose from an error is a core skill starting today.");
}

/* ---------------- SLIDE 31 — HANDS ON ---------------- */
{
  const s = slide();
  header(s, "Your Turn — Hands-On Activity");
  card(s,0.6,1.8,6.05,4.6,WHITE);
  s.addText("Task 1",{x:0.95,y:2.05,w:5,h:0.45,fontFace:BODY,fontSize:17,bold:true,color:TEAL});
  s.addText(bullets(["Type the Hello, World! program","Save it as hello.cpp","Press F9 to Build and Run","See your output — submit a screenshot"],{fontSize:15}),{x:0.95,y:2.55,w:5.4,h:3.6,valign:"top"});
  card(s,6.85,1.8,5.9,4.6,CARD);
  s.addText("Task 2 — Make it yours",{x:7.2,y:2.05,w:5,h:0.45,fontFace:BODY,fontSize:17,bold:true,color:AMBER});
  s.addText("Change the message to print your own name:",{x:7.2,y:2.55,w:5.2,h:0.6,fontFace:BODY,fontSize:14,color:MUTE});
  code(s,7.2,3.15,5.25,1.4,[
    {text:"cout << \"Hi, I am ",options:{color:"F4C77B"}},{text:"Juan",options:{color:"5AE68A"}},{text:"!\";",options:{color:"F4C77B",breakLine:true}},
  ]);
  s.addText("Then run it again. Change the name to yours!",{x:7.2,y:4.75,w:5.2,h:0.9,fontFace:BODY,fontSize:14,italic:true,color:INK,valign:"top"});
  s.addNotes("Circulate constantly during this activity — expect issues with semicolons, quotes, and capitalization. Task 2 gives fast finishers something to explore and makes the program feel personal. Have a few volunteers show their output on the projector.");
}

/* ---------------- SLIDE 32 — RECAP ---------------- */
{
  const s = slide();
  header(s, "Recap — What We Learned Today");
  const items=[
    ["A computer","Follows instructions: Input → Process → Output"],
    ["A program","The step-by-step instructions, written in C++"],
    ["Write → Compile → Run","How code becomes a result"],
    ["Code::Blocks","Our IDE — where we type, build & run"],
    ["The C++ skeleton","#include, main(), cout, return 0"],
    ["Our first program","We ran Hello, World! ✓"],
  ];
  const cols=2, cw=5.9, ch=1.3, x0=0.6, y0=1.75, gx=0.35, gy=0.28;
  items.forEach((it,i)=>{
    const cx=x0+(i%cols)*(cw+gx), cy=y0+Math.floor(i/cols)*(ch+gy);
    card(s,cx,cy,cw,ch,i===5?CARD:WHITE);
    badge(s,cx+0.28,cy+0.35,0.6,SEA,"✓");
    s.addText(it[0],{x:cx+1.05,y:cy+0.15,w:cw-1.2,h:0.5,fontFace:BODY,fontSize:16,bold:true,color:INK});
    s.addText(it[1],{x:cx+1.05,y:cy+0.66,w:cw-1.2,h:0.55,fontFace:BODY,fontSize:12.5,color:MUTE});
  });
  s.addNotes("Recap by ASKING, not telling — point to each card and have the class fill in the meaning. Active recall cements memory far better than re-reading. Congratulate them: on day one they already wrote and ran real software.");
}

/* ---------------- SLIDE 33 — REVIEW QUESTIONS ---------------- */
{
  const s = slide();
  header(s, "Review & Think Deeper");
  // Checkpoint question (quick understanding check)
  card(s,0.6,1.6,12.15,1.15,CARD);
  badge(s,0.9,1.85,0.65,AMBER,"?",DARK);
  s.addText([
    {text:"Checkpoint:  ",options:{bold:true,color:TEAL,fontSize:16}},
    {text:"Name the three steps a program goes through — from the code you type to the result on screen.",options:{color:INK,fontSize:16}},
  ],{x:1.75,y:1.6,w:10.7,h:1.15,fontFace:BODY,valign:"middle"});
  // Critical-thinking questions
  s.addText("Think deeper — discuss with a seatmate:",{x:0.7,y:2.95,w:11,h:0.4,fontFace:BODY,fontSize:14,bold:true,color:MUTE});
  const qs=[
    "In your own words, what is the difference between source code and a compiler?",
    "Why must a computer's instructions be so exact, when a friend can understand \"c u l8r\"?",
    "What do you think would happen if you removed the semicolon after cout? Why?",
    "A classmate's program won't run and shows an error. Is that a bad thing? Explain.",
    "Why do we write our code inside main() and not just anywhere?",
  ];
  card(s,0.6,3.4,12.15,3.15,WHITE);
  s.addText(qs.map((q,i)=>({text:q,options:{bullet:{indent:20},breakLine:i!==qs.length-1,paraSpaceAfter:10,fontFace:BODY,fontSize:15,color:INK}})),
    {x:1.0,y:3.65,w:11.4,h:2.7,valign:"top"});
  s.addNotes("Start with the Checkpoint question — a quick whole-class recall to confirm the core idea (answer: Write → Compile → Run) before moving to deeper thinking. The five questions below are think/pair/share, not quiz items — let students discuss with a seatmate for a minute, then share. Q2 and Q4 target critical thinking (precision, and reframing errors as helpful). No single 'correct' answers; reward reasoning.");
}

/* ---------------- SLIDE 34 — NEXT WEEK ---------------- */
{
  const s = slide(true);
  s.addText("See You Next Week!",{x:0.8,y:1.4,w:11.7,h:0.9,fontFace:HEAD,fontSize:40,bold:true,color:WHITE});
  s.addText("Week 2 — Variables and Data Types",{x:0.82,y:2.5,w:11.7,h:0.6,fontFace:BODY,fontSize:22,color:SEA});
  s.addText("We'll learn how programs store information — like labeled boxes for numbers, letters, and words.",
    {x:0.82,y:3.2,w:11.5,h:0.8,fontFace:BODY,fontSize:16,italic:true,color:"CFE9EC"});
  card(s,0.8,4.3,11.7,2.0,"0C384A");
  s.addText("Think about this before next week:",{x:1.1,y:4.5,w:11,h:0.4,fontFace:BODY,fontSize:15,bold:true,color:AMBER});
  s.addText([
    {text:"You're the scorekeeper at a basketball game. You keep track of Team A's points, Team B's points, and the current quarter — and these numbers keep changing the whole game.\n",options:{fontSize:15,color:"E8F4F6",breakLine:true,paraSpaceAfter:8}},
    {text:"Where and how should a program \"keep\" changing information like this while it runs?  We'll find out next week.",options:{fontSize:15,italic:true,color:"9FD9DD"}},
  ],{x:1.1,y:4.95,w:11.2,h:1.2,fontFace:BODY,valign:"top"});
  s.addNotes("End on curiosity, not homework — all hands-on happens in class and not everyone has a PC at home, so no at-home coding is assigned. Pose the basketball scorekeeper question aloud and let a few students guess. It primes 'variables' as labeled containers for changing values. Leave the room feeling capable and curious.");
}

p.writeFile({ fileName: "/sessions/magical-cool-shannon/mnt/outputs/Week01_Intro_to_Cpp.pptx" }).then(f=>console.log("WROTE", f, "slides:", n));
