const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  HeadingLevel, AlignmentType, BorderStyle, WidthType, ShadingType,
  LevelFormat, TabStopType, PageBreak
} = require('docx');
const fs = require('fs');

const CONTENT_W = 9360;
const G_BORDER = { style: BorderStyle.SINGLE, size: 4, color: "BBBBBB" };
const NO_BORDER = { style: BorderStyle.NONE,   size: 0, color: "FFFFFF" };
const ALL_B = { top: G_BORDER, bottom: G_BORDER, left: G_BORDER, right: G_BORDER };

// ── basic builders ────────────────────────────────────────────────────────
function tr(text, opts={}) {
  return new TextRun({ text, font:"Arial", size:22, ...opts });
}
function para(text) {
  return new Paragraph({
    spacing:{before:80,after:120},
    children:[tr(text)]
  });
}
function paraRuns(runs) {
  return new Paragraph({ spacing:{before:80,after:120}, children:runs });
}
function spacer() { return new Paragraph({children:[tr("")],spacing:{before:60,after:60}}); }
function indent(text) {
  return new Paragraph({
    spacing:{before:40,after:40},
    indent:{left:360},
    children:[tr(text)]
  });
}
function h1(text) {
  return new Paragraph({
    heading:HeadingLevel.HEADING_1, spacing:{before:400,after:180},
    children:[new TextRun({text,font:"Arial",size:36,bold:true,color:"1A5276"})]
  });
}
function h2(text) {
  return new Paragraph({
    heading:HeadingLevel.HEADING_2, spacing:{before:320,after:140},
    children:[new TextRun({text,font:"Arial",size:30,bold:true,color:"1F618D"})]
  });
}
function h3(text) {
  return new Paragraph({
    heading:HeadingLevel.HEADING_3, spacing:{before:240,after:100},
    children:[new TextRun({text,font:"Arial",size:26,bold:true,color:"2471A3"})]
  });
}
function h4(text) {
  return new Paragraph({
    heading:HeadingLevel.HEADING_4, spacing:{before:180,after:80},
    children:[new TextRun({text,font:"Arial",size:24,bold:true,color:"2980B9"})]
  });
}
function qr(label) {
  return new Paragraph({
    spacing:{before:40,after:80},
    children:[new TextRun({text:`[QR Code: ${label}]`,font:"Arial",size:20,italics:true,color:"888888"})]
  });
}
function fig(label) {
  return new Paragraph({
    spacing:{before:40,after:80},
    children:[new TextRun({text:`*Figure ${label}*`,font:"Arial",size:20,italics:true,color:"777777"})]
  });
}
// ── box builder ───────────────────────────────────────────────────────────
function box(header, hdrHex, bodyItems, bgHex) {
  const rows=[];
  rows.push(new TableRow({children:[new TableCell({
    borders:ALL_B,
    shading:{fill:hdrHex,type:ShadingType.CLEAR},
    margins:{top:80,bottom:80,left:160,right:160},
    width:{size:CONTENT_W,type:WidthType.DXA},
    children:[new Paragraph({children:[new TextRun({text:header,font:"Arial",size:22,bold:true,color:"FFFFFF"})]})]
  })]}));
  bodyItems.forEach(item=>{
    const children = typeof item==="string"
      ? [new Paragraph({spacing:{before:40,after:40},children:[tr(item)]})]
      : item;
    rows.push(new TableRow({children:[new TableCell({
      borders:ALL_B,
      shading:{fill:bgHex,type:ShadingType.CLEAR},
      margins:{top:80,bottom:80,left:160,right:160},
      width:{size:CONTENT_W,type:WidthType.DXA},
      children
    })]}));
  });
  return new Table({width:{size:CONTENT_W,type:WidthType.DXA},columnWidths:[CONTENT_W],rows});
}
// ── named boxes ───────────────────────────────────────────────────────────
function wordAlert(terms) {
  return box("🔤  Word Alert","117A65",
    terms.map(t=>[new Paragraph({spacing:{before:40,after:40},children:[
      new TextRun({text:t[0]+": ",font:"Arial",size:22,bold:true}),
      new TextRun({text:t[1],font:"Arial",size:22})
    ]})]),
  "E8F8F5");
}
function keyTerm(term,def) {
  return box("🔑  Key Term","6C3483",
    [[new Paragraph({spacing:{before:40,after:40},children:[
      new TextRun({text:term+": ",font:"Arial",size:22,bold:true}),
      new TextRun({text:def,font:"Arial",size:22})
    ]})]],
  "F5EEF8");
}
function dyk(text) { return box("💡  Did You Know?","1A5276",[text],"EBF5FB"); }
function reflect(text) { return box("🤔  Reflect","784212",[text],"FEF9E7"); }
function qq(q,a,b,c,d) {
  return box("⚡  Quick Quiz","1E8449",[
    [new Paragraph({spacing:{before:40,after:40},children:[new TextRun({text:q,font:"Arial",size:22,bold:true})]})],
    "a)  "+a,"b)  "+b,"c)  "+c,"d)  "+d
  ],"EAFAF1");
}
function topTech(name,text) { return box("🚀  Top Tech: "+name,"154360",[text],"EBF5FB"); }
function career(why,title,desc) {
  return box("💼  Career Connect","512E5F",[
    why,
    [new Paragraph({spacing:{before:40,after:40},children:[
      new TextRun({text:title+": ",font:"Arial",size:22,bold:true}),
      new TextRun({text:desc,font:"Arial",size:22})
    ]})]
  ],"F5EEF8");
}
function keyPoints(pts) {
  return box("📌  Key Points to Remember","1B2631",pts.map(p=>"• "+p),"F2F3F4");
}
function practical(title,steps,obs) {
  const rows=steps.map((s,i)=>[new Paragraph({spacing:{before:30,after:30},children:[
    new TextRun({text:(i+1)+".  ",font:"Arial",size:22,bold:true}),
    new TextRun({text:s,font:"Arial",size:22})
  ]})]);
  rows.push([new Paragraph({spacing:{before:60,after:40},children:[
    new TextRun({text:"👁  Observe: ",font:"Arial",size:22,bold:true}),
    new TextRun({text:obs,font:"Arial",size:22,italics:true})
  ]})]);
  return box("🖥  Practical Task: "+title,"1F618D",rows,"EBF5FB");
}
function learningAid(instruction, headers, rows, bonusQs) {
  const colW=Math.floor(CONTENT_W/headers.length);
  const tableRows=[];
  tableRows.push(new TableRow({children:[new TableCell({
    borders:ALL_B,shading:{fill:"1F618D",type:ShadingType.CLEAR},
    margins:{top:80,bottom:80,left:160,right:160},
    width:{size:CONTENT_W,type:WidthType.DXA},columnSpan:headers.length,
    children:[new Paragraph({children:[new TextRun({text:"📊  Learning Aid — "+instruction,font:"Arial",size:22,bold:true,color:"FFFFFF"})]})]
  })]}));
  tableRows.push(new TableRow({children:headers.map(h=>new TableCell({
    borders:ALL_B,shading:{fill:"2E86C1",type:ShadingType.CLEAR},
    margins:{top:60,bottom:60,left:120,right:120},
    width:{size:colW,type:WidthType.DXA},
    children:[new Paragraph({children:[new TextRun({text:h,font:"Arial",size:20,bold:true,color:"FFFFFF"})]})]
  }))}));
  rows.forEach((row,ri)=>{
    tableRows.push(new TableRow({children:row.map((cell,ci)=>new TableCell({
      borders:ALL_B,
      shading:{fill:ci===0?"D6EAF8":(ri%2===0?"EBF5FB":"FFFFFF"),type:ShadingType.CLEAR},
      margins:{top:60,bottom:60,left:120,right:120},
      width:{size:colW,type:WidthType.DXA},
      children:[new Paragraph({children:[new TextRun({text:cell,font:"Arial",size:20})]})]
    }))}));
  });
  bonusQs.forEach((q,qi)=>{
    tableRows.push(new TableRow({children:[new TableCell({
      borders:ALL_B,shading:{fill:"FEF9E7",type:ShadingType.CLEAR},
      margins:{top:60,bottom:60,left:120,right:120},
      width:{size:CONTENT_W,type:WidthType.DXA},columnSpan:headers.length,
      children:[new Paragraph({children:[
        new TextRun({text:"Bonus Q"+(qi+1)+": ",font:"Arial",size:20,bold:true}),
        new TextRun({text:q,font:"Arial",size:20})
      ]})]
    })]}));
  });
  return new Table({width:{size:CONTENT_W,type:WidthType.DXA},columnWidths:headers.map(()=>colW),rows:tableRows});
}
function cmpTable(headers,rows) {
  const colW=Math.floor(CONTENT_W/headers.length);
  const tableRows=[];
  tableRows.push(new TableRow({children:headers.map(h=>new TableCell({
    borders:ALL_B,shading:{fill:"1A5276",type:ShadingType.CLEAR},
    margins:{top:80,bottom:80,left:120,right:120},
    width:{size:colW,type:WidthType.DXA},
    children:[new Paragraph({children:[new TextRun({text:h,font:"Arial",size:21,bold:true,color:"FFFFFF"})]})]
  }))}));
  rows.forEach((row,ri)=>{
    tableRows.push(new TableRow({children:row.map((cell,ci)=>new TableCell({
      borders:ALL_B,
      shading:{fill:ci===0?"D6EAF8":(ri%2===0?"EBF5FB":"FFFFFF"),type:ShadingType.CLEAR},
      margins:{top:60,bottom:60,left:120,right:120},
      width:{size:colW,type:WidthType.DXA},
      children:[new Paragraph({children:[new TextRun({text:cell,font:"Arial",size:20,bold:ci===0})]})]
    }))}));
  });
  return new Table({width:{size:CONTENT_W,type:WidthType.DXA},columnWidths:headers.map(()=>colW),rows:tableRows});
}
function codeBox(title,lines) {
  return box("💻  "+title,"2C3E50",
    [lines.map(l=>new Paragraph({spacing:{before:10,after:10},children:[new TextRun({text:l,font:"Courier New",size:18,color:"F0F0F0"})]}))],
  "1C2833");
}
function projectBox(title,obj,pATitle,pAContent,pBTitle,pBContent) {
  const rows=[
    [new Paragraph({spacing:{before:40,after:40},children:[
      new TextRun({text:"Objective: ",font:"Arial",size:22,bold:true}),
      new TextRun({text:obj,font:"Arial",size:22})
    ]})],
    [new Paragraph({spacing:{before:40,after:20},children:[new TextRun({text:"Part A — Individual: "+pATitle,font:"Arial",size:22,bold:true})]})],
    pAContent,
    [new Paragraph({spacing:{before:40,after:20},children:[new TextRun({text:"Part B — Group/Paired: "+pBTitle,font:"Arial",size:22,bold:true})]})],
    pBContent,
  ];
  return box("🏆  Project Work: "+title,"17202A",rows,"F2F3F4");
}

// ═══════════════════════════════════════════════════════════════════════════
//  DOCUMENT CONTENT
// ═══════════════════════════════════════════════════════════════════════════
const C = [];   // children array

// ─── RUNNING HEADER ──────────────────────────────────────────────────────
C.push(new Paragraph({
  spacing:{before:0,after:80},
  tabStops:[{type:TabStopType.RIGHT,position:CONTENT_W}],
  children:[
    new TextRun({text:"Chapter 1: What is Artificial Intelligence?",font:"Arial",size:20,bold:true,color:"555555"}),
    new TextRun({text:"\t",font:"Arial",size:20}),
    new TextRun({text:"Grade 6 Computer Science",font:"Arial",size:20,color:"555555"}),
  ]
}));
C.push(new Paragraph({spacing:{before:60,after:40},children:[new TextRun({text:"Chapter 1",font:"Arial",size:30,bold:true,color:"1A5276"})]}));
C.push(h1("What is Artificial Intelligence?"));
C.push(spacer());

// ─── PREFACE ─────────────────────────────────────────────────────────────
C.push(h2("Preface"));
C.push(para("Imagine you are sitting in a cyber café near New Road, Kathmandu. You want to check your SEE results. You type the school's website address into the browser. You press Enter. The page loads in one second. But then something strange happens. A small box pops up at the bottom of the screen. It says: 'Welcome back! Would you like to see results for Physics, Maths, or all subjects?' The café computer remembers what you searched for last time. It already knows what you are looking for. You did not tell it. It figured it out on its own. That moment of quiet recognition — that small, helpful guess — is Artificial Intelligence at work."));
C.push(para("You have already used AI today. When you opened YouTube on your phone this morning, something decided which videos to show you first. It was not a person at YouTube's office choosing videos for you. It was a computer that had studied everything you had ever watched, liked, and paused on — and used all of that to predict what you would enjoy next. When your phone offered to correct a spelling mistake as you typed a message to your friend, that was AI reading your words in real time. When your mother paid an electricity bill through eSewa and the app sent a warning asking her to confirm the payment because the amount was larger than usual — that was AI keeping your family's money safe. AI is not something that exists only in science fiction films or in laboratories in America. It is here. It is in Kathmandu, in Pokhara, in Bhaktapur, in the phones in your classrooms and the computers in your school lab. Understanding it is one of the most important things you can learn right now."));
C.push(para("By the time you reach the last page of this chapter, you will be able to explain to anyone what Artificial Intelligence is and how it is different from ordinary computer software. You will understand the three main types of AI — including which ones exist today and which ones are still only ideas. You will know how computers learn from data, what a neural network is, and why a decision tree is called 'explainable AI.' You will be able to look at an AI tool used in Nepal — whether it is a fraud detection system, a weather prediction model, or a scholarship selection program — and ask intelligent questions about it: Is it fair? Who is responsible if it goes wrong? What data did it learn from? These are not questions for scientists only. They are questions for every citizen. And after reading this chapter, you will be ready to ask them with confidence."));
C.push(spacer());

// ─── LEARNING OUTCOMES ───────────────────────────────────────────────────
C.push(box("Things you will be able to do at the end of this chapter:","1A5276",[
  "Define Artificial Intelligence and explain how it differs from traditional computer programs",
  "Explain the concept of machine intelligence and compare it to human intelligence",
  "Identify examples of Narrow AI, General AI, and Super AI",
  "Describe how Machine Learning works and why it is different from traditional programming",
  "Differentiate between supervised, unsupervised, and reinforcement learning with examples",
  "Explain what a neural network is and describe its layers in simple terms",
  "Describe what Deep Learning is and give three real examples from Nepal",
  "Identify at least five ways AI is used in daily life across Nepal",
  "Analyse the benefits and risks of AI in education, healthcare, finance, and government",
  "Apply the five principles of responsible AI to evaluate a scenario",
  "Create and trace a decision tree to make a classification",
  "Evaluate whether an AI application is fair, transparent, and accountable",
],"EAF4FB"));
C.push(spacer());
C.push(new Paragraph({children:[new TextRun({text:"",font:"Arial",size:22})],pageBreakBefore:true}));

// ═══════════════════════════════════════════════════════════════════════════
// SECTION 1.1
// ═══════════════════════════════════════════════════════════════════════════
C.push(h2("1.1  What Is Artificial Intelligence?"));
C.push(qr("1.1 — What Is Artificial Intelligence? (Theory), (Basic)"));

C.push(para("Picture a village in the hills of Sindhupalchok. A farmer named Ram gets up before sunrise. He walks to his field and looks at the sky. He feels the wind. He smells the earth. He checks the colour of the clouds on the horizon over the mountains. Based on all of this — his experience, his senses, his memory of hundreds of past monsoon seasons — he makes a decision. He decides today is a good day to plant seedlings. He uses his intelligence to make that choice."));
C.push(para("Now picture a different scene. A scientist at the Department of Hydrology and Meteorology in Kathmandu sits at a computer. She does not go outside. She looks at a screen filled with data from hundreds of weather stations across Nepal. Temperature, humidity, wind direction, air pressure, satellite images — all collected automatically every hour. A computer program studies all of this data. It has also studied decades of past weather records. It makes a prediction: 'Monsoon rain will reach Sindhupalchok in 48 hours. Probability: 87%.' That computer program is using Artificial Intelligence."));
C.push(para("Both Ram and the computer are using intelligence. But they do it in very different ways. Ram uses his personal experience and feelings. The computer uses data and mathematics. Artificial Intelligence — often shortened to AI — is the field of computer science that tries to give machines the ability to do tasks that normally need human thinking. This includes understanding language, recognising objects in images, making decisions, solving problems, and learning from new information."));
C.push(para("The word 'artificial' means made by humans — not natural. So Artificial Intelligence is human-made intelligence. We build it into machines using software, mathematics, and enormous amounts of data. The goal is to create machines that can think, learn, and act in ways that are useful to people. AI does not have a brain. It does not have feelings. But with the right design and enough data, it can do some thinking tasks as well as a human — and some tasks much, much faster."));
C.push(para("AI is not a new idea. People have imagined thinking machines for hundreds of years. In ancient Greek stories, the god Hephaestus built mechanical servants that could walk and work. In the 1800s, a mathematician named Ada Lovelace imagined machines that could compose music. But the modern science of AI began in the 1950s. A British mathematician named Alan Turing asked a simple but powerful question: 'Can machines think?' He designed a test to answer it. In the Turing Test, a person has a text conversation with either a human or a machine — and tries to figure out which one they are talking to. If the machine can fool the person into thinking it is human, Turing argued, then we can say the machine is intelligent."));
C.push(para("Today, AI has come so far that some AI programs can pass a simple version of the Turing Test. But scientists have also learned that fooling a human in a conversation is only a small part of real intelligence. True intelligence involves understanding the world, having common sense, feeling emotions, being creative, and adapting to completely new situations. Modern AI is extremely powerful at some of these things — but still very limited at others. Understanding both the power and the limits of AI is the starting point for this entire chapter."));

C.push(wordAlert([
  ["Artificial Intelligence (AI)","The science of building computer systems that can do tasks requiring human-like thinking — such as understanding language, recognising images, or making decisions."],
  ["Algorithm","A clear set of step-by-step instructions that tells a computer exactly how to solve a problem."],
  ["Data","Information stored in a form a computer can read — such as numbers, text, images, sounds, or video recordings."],
  ["Turing Test","A test designed by Alan Turing to check if a machine can hold a conversation that a human cannot distinguish from talking with another human."],
]));

C.push(para("AI is important in Nepal right now for several reasons. Nepal's economy is growing. Its mobile internet use is rising rapidly. Government services are moving online. Businesses are expanding through platforms like Daraz and payment systems like eSewa and Khalti. All of these systems use AI in some form. A young person who understands AI today is better prepared for the careers, the citizenship decisions, and the daily life of tomorrow's Nepal."));
C.push(para("You might think of AI as something only for engineers and scientists. But this is not true. You do not need to write code to understand AI. You need to understand the ideas behind it — how machines learn, what they can and cannot do, and how their decisions affect real people. A doctor in Patan hospital needs to understand AI to know when to trust an AI diagnostic tool and when to question it. A student preparing for NEB examinations needs to understand AI to know how to use AI study tools wisely. A voter in Nepal needs to understand AI to think critically about how government services are automated. This chapter gives you that understanding."));

C.push(dyk("The first time a computer program beat a human at chess was in 1997. The program, called Deep Blue, defeated world champion Garry Kasparov in a six-game match. Deep Blue could analyse 200 million chess positions every second. But it could not do anything other than play chess. It could not have a simple conversation. It could not recognise a face. This connects to AI because it shows that even the earliest AI breakthroughs were very narrowly focused — powerful in one area and completely helpless in all others."));
C.push(spacer());

// 1.1.1
C.push(h3("1.1.1  A Brief History of Artificial Intelligence"));
C.push(para("The history of AI is a story of big dreams, long frustrations, and sudden breakthroughs. It helps to know this history because it explains why AI looks the way it does today — and why some promises about AI should be taken carefully."));
C.push(para("The formal birth of AI as a science happened in 1956 at a conference in Dartmouth, USA. A group of mathematicians and scientists, including John McCarthy, Marvin Minsky, and Claude Shannon, came together to discuss whether machines could think. John McCarthy coined the term 'Artificial Intelligence' at this meeting. The scientists were optimistic. Many thought that human-level AI was just 10 to 20 years away. They were wrong — but their ambition launched a whole new field of science."));
C.push(para("For the next 20 years, researchers built programs that could solve algebra problems, play checkers, and hold simple conversations in English. These were impressive, but they had a deep weakness: they could only work with information that was directly given to them by programmers. They could not learn new things on their own. By the 1970s and again in the 1980s, progress slowed dramatically. Funding dried up. These periods of low progress and disappointment are called 'AI winters'."));
C.push(para("The first major AI breakthrough that changed everyday life came in the 1990s. The internet gave computers access to vast amounts of text data. Researchers began experimenting with algorithms that could learn from this data rather than following fixed rules. This was the beginning of Machine Learning. In the 2000s, the rise of smartphones and social media created even more data. More data meant machines could learn better. Computers also became much faster and cheaper to build."));
C.push(para("The real revolution came in 2012. A type of AI called Deep Learning — using large neural networks trained on millions of images — suddenly outperformed every other system in a major image recognition competition. Researchers were shocked. Within a few years, deep learning transformed speech recognition, language translation, and medical image analysis. Today, it powers almost every major AI application you use — from your phone's voice assistant to YouTube's recommendation system."));
C.push(para("Nepal joined the story of AI gradually. Nepal first connected to the internet in 1993, through a handful of institutions in Kathmandu. Over the next 30 years, mobile internet grew rapidly. By 2024, Nepal had over 22 million internet users — more than two-thirds of its population. As internet use grew, so did data. And as data grew, Nepali businesses and government agencies began adopting AI tools for the first time. Today, AI is used in Nepali banks, hospitals, weather forecasting, e-commerce, and government services — and its use is growing every year."));

C.push(learningAid(
  "Complete the timeline below as you read Section 1.1.1. Fill in the missing years and events.",
  ["Year","Event","Significance for AI"],
  [
    ["1950","Alan Turing asks 'Can machines think?' and proposes the Turing Test","______"],
    ["1956","______","The term 'Artificial Intelligence' is first used"],
    ["1997","Deep Blue defeats chess world champion Garry Kasparov","______"],
    ["2012","______","Deep Learning breakthrough — AI image recognition improves dramatically"],
    ["1993","Nepal first connects to the internet","______"],
    ["______","Nepal reaches 22 million internet users","Nepal generates enough data to support AI adoption"],
  ],
  [
    "Bonus Q1: Why do you think AI progress was slow in the 1970s and 1980s? What was missing that we now have?",
    "Bonus Q2: Nepal connected to the internet in 1993 — more than 30 years ago. How do you think this slow start affected AI adoption in Nepal compared to countries like India or China?"
  ]
));
C.push(spacer());

// 1.1.2
C.push(h3("1.1.2  Human Intelligence vs Machine Intelligence"));
C.push(para("To understand what is special about AI, you must first understand how it is different from human intelligence. These two types of intelligence are not competitors. They are different in their nature, their strengths, and their weaknesses. The best results often come from combining them."));
C.push(para("Human intelligence grew over millions of years of evolution. The human brain has about 86 billion neurons — tiny cells that connect to each other and pass electrical signals. This network of neurons allows humans to think, feel, create, remember, and adapt. Human intelligence is flexible. A person who learns to cook can also learn to drive, to paint, to speak a new language, and to comfort a grieving friend — often without any formal instruction for each new skill."));
C.push(para("Machine intelligence does not grow naturally. It is designed and built by human engineers. It runs on computer hardware — electronic circuits, memory chips, and processors. A machine processes information as numbers — everything is converted into sequences of zeros and ones. Unlike the human brain, which handles many types of thinking at once, a single AI system is usually built for one specific task. It is very good at that task. And it is helpless at everything else."));
C.push(para("Human intelligence includes something called common sense. Common sense is the basic understanding of how the world works — knowledge that most people share without being taught it directly. You know that if you put a glass on the edge of a table, it might fall. You know that people need to sleep. You know that if a friend is crying, they might need comfort. These seem obvious to a human. But they are extremely hard to teach a machine. AI systems regularly fail at tasks that any child could handle easily — because they lack this basic worldly understanding."));
C.push(para("One of the most important differences is speed. A human doctor reading X-rays can check about 40 to 80 images in a day before fatigue sets in and errors increase. An AI system trained to read the same X-rays can check 50,000 images in the same time — and it does not get tired. An AI translating text from Nepali to English works at a speed of millions of words per hour. This raw processing speed is one of AI's greatest practical advantages."));
C.push(para("But speed is not everything. A machine reading 50,000 X-rays only works well if it was trained correctly. If the training data was wrong, if the images were taken with different equipment than the AI was trained on, or if the disease appears in a way the AI has never seen before — it can make serious errors with complete confidence. A skilled human doctor, even reading slowly, would notice that something was unfamiliar and seek a second opinion. This awareness of uncertainty — knowing what you do not know — is something humans have and AI largely lacks."));

C.push(cmpTable(
  ["Dimension","Human Intelligence","Machine Intelligence"],
  [
    ["Source","Evolved over millions of years in biological brains","Designed and programmed by human engineers"],
    ["Speed","Slow — thousands of calculations per second at best","Extremely fast — billions per second"],
    ["Learning","Learns from experience, conversation, and observation","Learns from data — needs very large amounts"],
    ["Creativity","High — can produce art, music, stories, new inventions","Limited — mostly combines existing patterns"],
    ["Common sense","Strong — understands the world naturally","Very weak — struggles with simple real-world reasoning"],
    ["Emotion","Yes — feelings shape decisions and relationships","None — no feelings, no empathy, no fear"],
    ["Memory","Imperfect — can forget or distort memories over time","Perfect for stored data — never forgets"],
    ["Energy","Food, sleep, rest — breaks down under exhaustion","Electricity — works continuously without rest"],
    ["Flexibility","Can switch between completely different tasks easily","Usually fixed to one specific task"],
    ["Self-awareness","Yes — humans know they exist and reflect on it","No — AI has no awareness of itself or the world"],
    ["Decision under uncertainty","Uses judgment, intuition, and experience","Requires clear probability calculations"],
    ["Nepal example","A doctor in Patan Hospital using experience and judgment","AI at Nepal Rastra Bank detecting unusual transactions"],
  ]
));
C.push(spacer());

C.push(para("This comparison shows that human and machine intelligence complement each other. The best AI applications in Nepal today combine both. An AI tool at a hospital reads thousands of scans quickly. A human doctor reviews the ones the AI flags. Together, they catch more problems than either could alone. This is called human-in-the-loop AI — the human remains part of the decision process."));
C.push(para("There is also a concept called emotional intelligence — the ability to understand and manage emotions, to recognise how others are feeling, and to respond with empathy. Emotional intelligence is deeply human. It helps us lead teams, support friends, negotiate conflicts, and raise children. No AI system has genuine emotional intelligence. Some chatbots are designed to sound empathetic — but this is a simulation. They do not actually feel anything. This distinction matters, especially when AI is used in sensitive areas like mental health support, grief counselling, or child education."));

C.push(keyTerm("Artificial Intelligence","A branch of computer science focused on building systems that can perform tasks — such as learning, reasoning, recognising patterns, and making decisions — that typically require human intelligence."));

C.push(reflect("Think about your favourite teacher at school. They explain things in different ways for different students. They notice when a student is confused before the student even asks a question. They tell stories and jokes to make lessons memorable. They encourage you when you are nervous before an exam. Now think about an AI teaching tool on a tablet. How do you think AI could help your teacher do their job better? What parts of teaching do you think AI could never replace — no matter how advanced it becomes?"));

C.push(qq(
  "Which of the following is something human intelligence can do that machine intelligence currently cannot?",
  "Process millions of numbers in one second",
  "Recognise a handwritten word in a photograph",
  "Feel genuine empathy for someone who is suffering",
  "Translate a sentence from Nepali to English"
));
C.push(spacer());

C.push(topTech("GPT-4 and Large Language Models","GPT-4 is one of the world's most advanced AI language models, made by OpenAI. It can write essays, answer questions, summarise documents, and hold conversations in dozens of languages including Nepali. Students and teachers across South Asia — including Nepal — are beginning to use GPT-4 as a research and writing aid. This connects to human vs machine intelligence because GPT-4 shows how far machine language ability has come — yet it still lacks common sense, real understanding, and any awareness of what it is saying."));

C.push(career(
  "Understanding the difference between human and machine intelligence helps professionals decide when to trust AI and when to rely on human judgment. This knowledge prevents dangerous over-reliance on technology.",
  "Clinical Data Analyst at a Kathmandu Hospital",
  "A clinical data analyst at hospitals like Tribhuvan University Teaching Hospital reviews AI-generated patient risk scores. They check whether the AI's recommendations make clinical sense, flag cases where the AI is likely wrong, and explain the AI's outputs to doctors who are not technology specialists. They bridge the gap between the machine and the human expert."
));

C.push(keyPoints([
  "Artificial Intelligence is the science of giving machines the ability to perform tasks that normally need human thinking.",
  "Human intelligence is flexible, creative, and emotional — machine intelligence is fast, consistent, and narrow.",
  "Alan Turing proposed the Turing Test in 1950 as a way to measure machine intelligence.",
  "AI was formally named as a science at the Dartmouth Conference in 1956.",
  "The Deep Learning breakthrough in 2012 started the modern era of powerful AI applications.",
  "Nepal first connected to the internet in 1993 and now has over 22 million internet users.",
  "Common sense — basic knowledge about how the world works — is something humans have naturally but AI struggles to acquire.",
  "Human-in-the-loop AI combines human judgment with machine speed for better decisions.",
]));
C.push(spacer());
C.push(new Paragraph({children:[new TextRun({text:"",font:"Arial"})],pageBreakBefore:true}));

// ═══════════════════════════════════════════════════════════════════════════
// SECTION 1.2
// ═══════════════════════════════════════════════════════════════════════════
C.push(h2("1.2  Types of Artificial Intelligence"));
C.push(qr("1.2 — Types of Artificial Intelligence (Theory), (Basic)"));

C.push(para("Walk into any bookshop on New Road, Kathmandu, and you will find books about AI on the shelves. Some promise that AI will cure all diseases. Others warn that AI will destroy all jobs. Some describe robots that think and feel like humans. It is easy to get confused about what AI can and cannot do right now — because people use the word 'AI' to describe systems that are actually very different from each other."));
C.push(para("Scientists classify AI into three broad categories based on how capable it is. The first and only type that exists today is Narrow AI — sometimes called Weak AI. The second type, General AI — sometimes called Strong AI — is what researchers are working toward but have not yet achieved. The third type, Super AI — also called Artificial Superintelligence — is still entirely in the domain of theory and imagination. Understanding these three types gives you a much clearer picture of where AI actually stands right now, and where it might go in the future."));
C.push(para("The journey from Narrow AI to General AI to Super AI is not a smooth escalator that scientists are riding steadily upward. It is more like climbing a mountain range where each peak is a new challenge. We have climbed the first peak — Narrow AI — and we are standing at its summit, looking at the next peak — General AI — which is still far away and surrounded by clouds. Whether and when we will reach it is genuinely uncertain."));
C.push(spacer());

// 1.2.1
C.push(h3("1.2.1  Narrow AI (Weak AI)"));
C.push(para("Narrow AI is the only form of AI that exists in the real world today. The word 'narrow' means that this type of AI is focused on one specific task. It can do that task extremely well — often better than any human. But it can do nothing else. If you take it outside its specific task, it is completely useless."));
C.push(para("Think about the AI that helps Daraz recommend products to you when you browse their website. This AI studies your browsing history, your purchase history, and the behaviour of millions of other users. It finds patterns. It predicts which products you are most likely to click on or buy. It is brilliantly good at this task. But it cannot also translate your text messages into English. It cannot help your doctor read an X-ray. It cannot tell you today's weather in Pokhara. Each of those tasks needs a different, separate AI system."));
C.push(para("Narrow AI exists in many forms. Some forms use machine learning — where the AI learns patterns from data. Others use rule-based systems — where human experts write thousands of 'if-then' rules. Some use computer vision — the ability to understand images and video. Others use natural language processing — the ability to understand and generate text and speech. All of these are types of Narrow AI, each trained for its own specific purpose."));
C.push(para("The range of tasks that Narrow AI can do is astonishing. Face recognition systems at Nepal's international airport can identify a passenger from a crowd of thousands in under a second. Spam filters in your email account read every incoming message and decide in milliseconds whether it is genuine or junk. Music streaming apps predict which songs you will love before you have heard them. Traffic cameras at Kalanki junction count vehicles and measure the speed of traffic automatically. All of these are Narrow AI systems doing their one job extremely well."));
C.push(para("Narrow AI is also the foundation of Nepal's growing digital economy. eSewa uses Narrow AI to detect fraudulent transactions. Khalti uses it to identify unusual login attempts. NTC (Nepal Telecom) uses it to predict which parts of its network are likely to fail and send maintenance teams before the failure happens. The NEB uses image-recognition AI to scan and process optical answer sheets for national examinations. These are not futuristic ideas — they are happening right now, in Nepal, every day."));

C.push(wordAlert([
  ["Narrow AI","An AI system trained to do one specific task — it cannot apply its skills to any other area."],
  ["Computer vision","The ability of an AI to understand and interpret images and videos — used in face recognition, security cameras, and medical imaging."],
  ["Natural Language Processing (NLP)","The ability of an AI to understand and generate human language — used in chatbots, voice assistants, and translation tools."],
  ["Rule-based system","An AI that follows a fixed set of 'if-then' rules written by human experts, rather than learning from data."],
  ["Spam filter","A Narrow AI that reads emails and decides which ones are unwanted junk — keeping your inbox clean automatically."],
]));

C.push(para("One important thing to understand about Narrow AI is that it does not generalise. Generalise means to take something learned in one situation and apply it to a different situation. A human child who learns to count apples can immediately count oranges, coins, and stars — because they understand the concept of counting. A Narrow AI trained to count apples would be baffled by oranges unless it was specifically retrained on oranges. This inability to generalise is one of the key limitations that separates Narrow AI from the next level."));
C.push(para("Another limitation is brittleness. Brittle means easily broken by small changes. A face recognition AI trained mostly on clear, well-lit frontal photos can fail badly when given a photo taken in dim light, from an angle, or showing a face with unusual makeup. A language translation AI trained on standard Nepali text can struggle with Newari words mixed into a Kathmandu conversation. The AI's performance can drop sharply when it encounters something slightly outside its training experience."));
C.push(para("Despite these limitations, Narrow AI is enormously valuable. The world's most important AI breakthroughs of the past decade — self-driving vehicles, real-time language translation, medical diagnostic imaging, and advanced language chatbots — are all Narrow AI. They are narrow in the technical sense, but they solve real, important problems and save real lives. Nepal's future growth will depend heavily on how well Nepali businesses, hospitals, schools, and government agencies can use Narrow AI tools wisely."));

C.push(dyk("There are more AI systems running right now than there are people on Earth. Every second, thousands of Narrow AI systems are making decisions: approving or declining credit card transactions, selecting which advertisements to show on a webpage, deciding the order of search results, routing emergency calls to the nearest police station, predicting stock prices, and composing personalised emails. This connects to Narrow AI because almost all of these systems are specialised — each doing exactly one job without any awareness of the others."));

C.push(qq(
  "A company builds an AI system that can read handwritten Nepali addresses on parcels and automatically sort them to the correct delivery area. What type of AI is this?",
  "General AI",
  "Super AI",
  "Narrow AI",
  "Human-level AI"
));
C.push(spacer());

// 1.2.2
C.push(h3("1.2.2  General AI (Strong AI)"));
C.push(para("General AI is the kind of AI you see in science fiction films. It is an AI that could do any intellectual task that a human can do. It would not be limited to one subject or one skill. It would be able to hold a deep conversation, then design a building, then diagnose an illness, then write a poem — switching between these completely different tasks the way a person can. It would have something like common sense. It would understand context. It would adapt to situations it had never seen before."));
C.push(para("Here is the most important fact about General AI: it does not exist. Not even close. Despite the impressive advances in AI over the past decade, no researcher has yet built a system with the flexible, general intelligence of even a young child. ChatGPT can write a beautiful essay and translate text between dozens of languages — but it cannot walk across a room, pick up a cup of tea, and hand it to someone. These are things a toddler can do. The gap between the narrow, data-driven intelligence of today's AI and the flexible intelligence of a human brain is still enormous."));
C.push(para("Why is General AI so hard? There are several deep reasons. First, we do not fully understand how human intelligence works. The human brain is the most complex object we know of in the universe — with 86 billion neurons making 100 trillion connections. We do not have a complete theory of how it produces consciousness, creativity, common sense, or emotional understanding. Without understanding these things in humans, it is very hard to recreate them in machines."));
C.push(para("Second, General AI would need to integrate many types of intelligence that are currently separate. Today, we have separate AI systems for vision, for language, for movement, for reasoning, and for planning. Building a single system that integrates all of these the way a human brain does is an entirely unsolved problem. Some researchers are working on what they call 'multimodal AI' — systems that can handle text, images, sounds, and video together. This is a step toward General AI. But integration of these skills into flexible, real-world intelligence is still far away."));
C.push(para("When experts are asked to predict when General AI will arrive, they give very different answers. Some believe it will arrive within 20 to 30 years as computing power and data grow. Others believe it could take a century or more. Some believe it may never be built in the form we imagine. A small group of experts believes it may never be built at all because human intelligence may require something — perhaps consciousness itself — that cannot be replicated in a machine. This is one of the most fascinating open questions in all of science."));

C.push(wordAlert([
  ["General AI","A type of AI — not yet built — that would be able to perform any intellectual task a human can, across all subjects and situations."],
  ["Generalise","To take knowledge learned in one area and successfully apply it to a completely different area — something humans do easily but machines struggle with."],
  ["Consciousness","The state of being aware of yourself and your surroundings — a feature of human minds that AI does not yet have."],
  ["Multimodal AI","An AI system that can process and understand multiple types of information at once — such as text, images, and speech together."],
]));

C.push(para("It is important not to confuse today's most advanced AI with General AI. ChatGPT-4, Google's Gemini, and other powerful AI tools are impressive. They can do things that seemed impossible ten years ago. But they are still Narrow AI — very advanced, but still narrow. They were trained on text and they work with text. They do not understand the world. They do not have experiences, feelings, or genuine curiosity. When a language AI gives you a wrong answer with complete confidence — a common problem called hallucination — it is not lying. It simply has no way to know what it does not know. That is a fundamentally different situation from a human expert who knows the limits of their knowledge."));

C.push(reflect("Imagine a General AI is built and installed in every school in Nepal. It can teach any subject, answer any question, tutor each student individually in their own language, and adapt its teaching style perfectly to each learner. It is available 24 hours a day, seven days a week, and costs almost nothing to run. How do you think this would change schools in Nepal — especially in remote districts where there are very few qualified teachers? What might be lost if human teachers were replaced entirely?"));

C.push(topTech("Artificial General Intelligence Research — DeepMind and OpenAI","Both DeepMind (owned by Google) and OpenAI are actively working toward General AI. DeepMind's AlphaFold system — which predicted the shape of almost every known protein — is seen as a step toward more general scientific reasoning. OpenAI's long-term mission is to build safe General AI for the benefit of humanity. This connects to General AI because these efforts show that while we are not there yet, the world's most advanced research teams are actively pursuing it."));

// 1.2.3
C.push(h3("1.2.3  Super AI (Artificial Superintelligence)"));
C.push(para("Super AI goes beyond General AI. It is an AI that would be smarter than the most intelligent human being who has ever lived — in every possible domain. It would solve in minutes problems that take human scientists decades. It would discover new medicines, design new materials, write better laws, compose more beautiful music, and understand the universe more deeply than any person ever could. Super AI would not just match human intelligence. It would surpass it by an enormous margin."));
C.push(para("Like General AI, Super AI does not exist. It is entirely a concept for the future. But unlike General AI — which many people agree is simply very hard to build — Super AI raises questions that go far beyond engineering. If a machine were smarter than all humans in every way, how would humans control it? How would we make sure it shared our values and worked toward human well-being rather than its own goals? These questions have no easy answers — and some of the world's most brilliant scientists take them very seriously."));
C.push(para("Philosopher Nick Bostrom, who wrote an important book called 'Superintelligence,' argues that building Super AI is one of the most dangerous things humanity could ever do — unless we solve the alignment problem first. The alignment problem is the challenge of making sure an AI's goals are aligned with human values. An AI that is smarter than all humans but has slightly wrong goals could cause enormous harm before anyone could stop it. Other scientists, like Yann LeCun at Meta, believe these fears are exaggerated and that we are still so far from Super AI that worrying about it now is not productive."));
C.push(para("For Nepal, Super AI is not an immediate practical concern. But it is part of the reason why ethics and responsible AI development matter so much right now. The habits, laws, and values that Nepal's society develops around today's Narrow AI will shape how the country is prepared for whatever comes next. A country that thinks carefully about AI fairness, transparency, and accountability at the Narrow AI stage will be much better positioned if and when more powerful AI arrives."));

C.push(wordAlert([
  ["Super AI","A future AI that would surpass the intelligence of the smartest human in every possible area — this does not exist today."],
  ["Alignment problem","The challenge of making sure an advanced AI's goals and values match what is good for human beings."],
  ["Artificial Superintelligence (ASI)","Another name for Super AI — a machine that would be smarter than all humans combined in every intellectual area."],
]));

C.push(learningAid(
  "Compare the three types of AI. Fill in the blank cells.",
  ["Feature","Narrow AI","General AI","Super AI"],
  [
    ["Does it exist today?","Yes","______","______"],
    ["Can it do many different tasks?","No — one task only","______","______"],
    ["Is it smarter than humans?","In its one task only","______","Yes — in every area"],
    ["Main current example","eSewa fraud detection","______","______"],
    ["Biggest challenge","Brittle outside its training","Understanding and common sense","______"],
    ["Nepal relevance right now","Very high — used daily","______","Very low — distant future"],
  ],
  [
    "Bonus Q1: Many people think ChatGPT is General AI because it can answer so many different questions. Why is this not actually true?",
    "Bonus Q2: If Super AI were built tomorrow, name two ways it could help Nepal — and two serious risks it could create for a developing country."
  ]
));
C.push(spacer());

C.push(qq(
  "A scientist builds an AI that can pass medical exams, write legal contracts, teach mathematics, and compose music — switching freely between all of these tasks. What type of AI is this?",
  "Narrow AI",
  "Super AI",
  "General AI",
  "Deep Learning AI"
));
C.push(spacer());

C.push(career(
  "Understanding the different types of AI helps technology professionals set realistic expectations, avoid hype, and focus their work on what is actually achievable right now.",
  "Technology Policy Adviser at Nepal's Ministry of Communication and Information Technology",
  "A technology policy adviser helps the government decide which AI technologies to invest in and how to regulate them. They research what types of AI are mature enough to deploy safely in public services, write briefing documents for ministers, and represent Nepal at international AI governance discussions."
));

C.push(keyPoints([
  "Narrow AI is the only type of AI that exists today — it is highly capable but limited to one specific task.",
  "General AI would be able to do any intellectual task a human can do — but it has not been built yet.",
  "Super AI would surpass human intelligence in every area — it is a theoretical future concept.",
  "The gap between today's Narrow AI and General AI is enormous — far larger than most people realise.",
  "The alignment problem is the challenge of making sure advanced AI has goals that match human values.",
  "Nepal uses Narrow AI daily in banking, healthcare, education, and government services.",
  "Understanding the difference between AI types helps citizens and professionals evaluate AI claims accurately.",
]));
C.push(spacer());
C.push(new Paragraph({children:[new TextRun({text:"",font:"Arial"})],pageBreakBefore:true}));

// ═══════════════════════════════════════════════════════════════════════════
// SECTION 1.3
// ═══════════════════════════════════════════════════════════════════════════
C.push(h2("1.3  How Computers Learn: Machine Learning"));
C.push(qr("1.3 — How Computers Learn: Machine Learning (Theory), (Premium)"));

C.push(para("Suppose you are the teacher of a Grade 3 class in a school in Chitwan. You want to teach your students to tell the difference between a bus and a truck. You do not write a rule sheet and hand it out. You do not say: 'A bus has more than 20 windows and carries passengers while a truck has a loading platform and carries goods.' Instead, you show them pictures. You say: 'This is a bus. This is a truck. This is a bus. This is a truck.' After seeing 50 examples, the children just know the difference. They learned it from examples — not from rules."));
C.push(para("Machine Learning works in almost exactly the same way. Instead of a programmer writing every rule, the machine is shown many examples. It studies those examples. It finds patterns in them. Then it uses those patterns to make decisions about new examples it has never seen before. Machine Learning is the most important idea in modern AI — it is the engine that powers almost everything AI does today."));
C.push(para("The idea behind Machine Learning is not complicated. But making it work at the scale needed for real applications — millions of examples, thousands of types of decisions, real-time processing — requires enormous computing power and careful engineering. Let us first understand the basic idea very clearly before we look at the different ways machines can learn."));
C.push(para("Here is a simple way to understand the difference between traditional programming and Machine Learning. In traditional programming, a human programmer writes the rules. The computer follows those rules exactly. The output is whatever those rules produce. In Machine Learning, the human provides examples of inputs and the correct outputs. The machine finds its own rules by studying the examples. The output is a model — a set of internal patterns — that the machine uses to handle new inputs it has never seen before."));

C.push(wordAlert([
  ["Machine Learning (ML)","A way of teaching a computer to make decisions by showing it many examples, so it finds its own patterns instead of following rules written by a programmer."],
  ["Training data","The collection of labelled examples used to teach a Machine Learning model — the bigger and better this data, the better the AI learns."],
  ["Model","The result of Machine Learning — the set of internal patterns and rules the AI has discovered from its training data."],
  ["Prediction","The decision or output that a trained Machine Learning model makes when it sees new data it has not encountered before."],
  ["Feature","A specific piece of information that the AI uses to make its decision — like the colour, size, or shape of an object."],
]));

// 1.3.1
C.push(h3("1.3.1  Traditional Programming vs Machine Learning"));
C.push(para("To understand Machine Learning clearly, it helps to compare it directly with traditional programming. This comparison reveals a fundamental shift in how computers solve problems — a shift that is at the heart of the AI revolution."));
C.push(para("In traditional programming, the programmer is in complete control. Suppose you want a program to calculate the NTC mobile bill for a postpaid customer. The programmer writes: take the number of minutes used, multiply by 1.5 rupees per minute, add the data charge at 0.5 rupees per MB, add any SMS charges at 0.25 rupees per message, then add 13% VAT, then subtract any promotional discounts. The computer follows these steps exactly. Every time. For every customer. The program is correct as long as the rules are correctly written. If the rules change — if NTC changes its prices — the programmer must update the code."));
C.push(para("This works perfectly for problems where the rules are known, clear, and stable. Billing calculations, sorting lists, adding numbers, and following a fixed process are all excellent applications of traditional programming. The rules can be written down. The computer can follow them. The result is predictable and reliable."));
C.push(para("But now consider a harder problem. You want a program that can look at a handwritten address on a parcel and identify which district in Nepal it belongs to. Nepali handwriting varies enormously from person to person. The same letter can look completely different depending on who wrote it, what pen they used, how fast they wrote, and how old the paper is. Writing a set of rules that covers every possible way a human being might write the letter 'क' or 'प' is practically impossible. There are simply too many variations."));
C.push(para("This is exactly where Machine Learning comes in. Instead of writing rules, you collect thousands of photographs of handwritten Nepali addresses — all correctly labelled with the right district names. You feed this data to a Machine Learning algorithm. The algorithm studies all the images. It finds patterns in how different handwriting styles represent different letters. It builds an internal model. Now, when it sees a new handwritten address it has never seen before, it uses its model to make a prediction. It does not follow rules. It uses patterns learned from examples."));
C.push(para("The shift from traditional programming to Machine Learning is one of the most important changes in the history of computing. It means computers can now tackle problems that were previously impossible to solve with software — problems involving human language, human faces, natural images, and complex patterns in huge datasets. This shift is why AI has become so powerful in the last decade. Almost every impressive AI achievement you can name — self-driving vehicles, voice assistants, language translation, medical diagnosis — is powered by Machine Learning."));

C.push(cmpTable(
  ["Aspect","Traditional Programming","Machine Learning"],
  [
    ["Who writes the rules?","Human programmer writes every rule","Machine finds patterns from data automatically"],
    ["What does the programmer provide?","Rules + Input Data","Labelled Examples (Input + Correct Output)"],
    ["What does the computer produce?","Direct output from the rules","A Model that can make new predictions"],
    ["Works best when...","Rules are known and can be written clearly","Rules are too complex or unknown"],
    ["Handles new situations?","No — fails if situation not covered by rules","Yes — can handle new inputs using learned patterns"],
    ["Needs large data?","No — works with rules only","Yes — more data almost always means better performance"],
    ["Example in Nepal","NTC postpaid billing calculator","eSewa fraud detection system"],
    ["Explainability","High — you can read every rule","Varies — some models are explainable, others are not"],
    ["Flexibility","Low — must rewrite code to change behaviour","High — improve by providing more training data"],
    ["Time to develop","Fast for simple rule-based problems","Slower — requires data collection, training, and testing"],
  ]
));
C.push(spacer());

// 1.3.2
C.push(h3("1.3.2  The Three Types of Machine Learning"));
C.push(para("Machine Learning is not a single technique. It is a family of techniques, each suited to a different type of problem. Scientists have developed three main approaches, and each one works differently. Understanding all three is important because different AI applications in Nepal use different approaches — and knowing which one a system uses helps you understand its strengths and limitations."));

// 1.3.2.1
C.push(h4("1.3.2.1  Supervised Learning"));
C.push(para("Supervised learning is the most common and most widely used type of Machine Learning. The word 'supervised' refers to the fact that the training data is supervised — meaning every example comes with a label, which is the correct answer. The machine learns by comparing its guesses to the labels and adjusting itself to make fewer errors."));
C.push(para("Imagine you work at Nepal Rastra Bank and you are building an AI system to detect counterfeit banknotes. You collect thousands of real banknotes and thousands of fake banknotes. For each banknote, you record its features: the colour intensities, the texture patterns, the security thread position, the watermark clarity. You label each one: 'Real' or 'Fake.' You feed all of this labelled data to a supervised learning algorithm. The algorithm studies the features that separate real notes from fake ones. It builds a model. Now, when a bank teller scans a new note, the AI uses its model to predict: Real or Fake?"));
C.push(para("Supervised learning is used for two main types of tasks. The first is classification — sorting things into categories. 'Is this email spam or not spam?' 'Is this X-ray showing pneumonia or not?' 'Is this transaction fraudulent or legitimate?' The second is regression — predicting a number. 'What will the temperature in Kathmandu be tomorrow?' 'What price will this land in Lalitpur sell for?' 'How many parcels will Daraz need to deliver next week?' Both classification and regression learn from labelled examples."));
C.push(para("The quality of supervised learning depends almost entirely on the quality and quantity of the training data. If you want an AI to detect fraud in eSewa transactions, you need thousands of examples of both genuine transactions and fraudulent ones — correctly labelled. If the labels are wrong, the AI learns the wrong patterns. If there are too few examples, the AI does not see enough variation to build a reliable model. Collecting and labelling high-quality training data is one of the most important and most time-consuming parts of building a Machine Learning system."));

C.push(wordAlert([
  ["Supervised learning","Machine Learning where every training example has a label — the machine learns by comparing its guesses to the correct answers."],
  ["Label","The correct answer attached to a training example — like writing 'cat' on a photo of a cat or 'spam' on a junk email."],
  ["Classification","A supervised learning task that sorts inputs into categories — like 'spam/not spam' or 'genuine/fraudulent'."],
  ["Regression","A supervised learning task that predicts a number — like tomorrow's temperature or the price of a house."],
  ["Overfitting","When a model learns the training data too perfectly and fails to generalise to new data — like memorising answers without understanding the subject."],
]));

C.push(para("One important problem in supervised learning is called overfitting. This happens when the AI learns the training data so precisely that it cannot generalise to new data. Think of a student who memorises the exact answers to last year's SEE exam questions without understanding the concepts. They will score perfectly on that exact exam — but fail a different set of questions on the same topics. An overfitted AI does the same thing: it performs perfectly on its training data but fails on real-world data. Preventing overfitting is one of the key engineering challenges in Machine Learning."));
C.push(para("Supervised learning is used extensively in Nepal. eSewa and Khalti use it for fraud detection — training on labelled examples of genuine and fraudulent transactions. NEB uses it for scanning and reading multiple-choice answer sheets. Hospital AI tools use it for recognising diseases in X-rays and ultrasound images. Bank loan systems use it to predict credit risk. In every case, the AI was trained on labelled examples collected from real Nepali data."));

// 1.3.2.2
C.push(h4("1.3.2.2  Unsupervised Learning"));
C.push(para("Unsupervised learning takes a completely different approach. The machine is given data with no labels at all. There are no correct answers provided. The machine has to find structure, patterns, and groups in the data entirely on its own. This might sound impossible — but it is actually very powerful for discovering hidden patterns that humans would never have spotted."));
C.push(para("Imagine Ncell has data on the phone usage of 10 million subscribers across Nepal. They do not know in advance what groups or patterns exist in this data. They give all the data — call times, data usage amounts, top-up frequencies, locations, device types — to an unsupervised learning algorithm and say: 'Find groups of similar users.' The algorithm analyses the data. It discovers that some users make many short calls early in the morning — these might be farmers or market traders. Others use large amounts of data late at night — these might be students or night shift workers. Others use very little and only top up on the first of each month — these might be elderly users on basic plans."));
C.push(para("Ncell's marketing team did not tell the algorithm to look for farmers, students, or elderly users. The algorithm found these groups by itself. This is the power of unsupervised learning — it can reveal structure in data that no human thought to look for. Once the groups are found, humans can study them, give them names, and use them to make better decisions."));
C.push(para("The most common unsupervised learning technique is called clustering. Clustering algorithms group similar data points together. Items within the same cluster are more similar to each other than to items in other clusters. k-Means is one of the most widely used clustering algorithms. It works by randomly placing a set number of cluster centres in the data space, then repeatedly reassigning each data point to its nearest centre and recalculating the centre positions, until the clusters stabilise."));

C.push(wordAlert([
  ["Unsupervised learning","Machine Learning where the computer is given unlabelled data and must find its own patterns and groups without any correct answers."],
  ["Clustering","An unsupervised learning technique that groups similar data points together into clusters based on their shared features."],
  ["k-Means","A popular clustering algorithm that divides data into a fixed number of groups by finding the most natural cluster centres."],
  ["Anomaly detection","Using unsupervised learning to find unusual data points that do not fit the normal patterns — used in fraud detection and network security."],
]));

C.push(para("Unsupervised learning is also used for anomaly detection — finding the odd ones out. If you model the normal pattern of transactions on eSewa, any transaction that falls far outside that pattern is an anomaly — a potential fraud. The AI does not need labelled fraud examples to do this. It simply learns what 'normal' looks like and flags anything that is far from normal. This is very valuable when labelled examples of fraud are rare or hard to collect."));
C.push(para("Businesses on Daraz use unsupervised learning to understand customer behaviour and group products into recommendation categories. Government departments in Nepal use it to find unusual patterns in tax records — businesses whose declared income seems inconsistent with their actual transactions. Hospitals are beginning to use it to find patterns in patient data that predict who is likely to be readmitted after discharge. The key feature of all these applications is that no one told the algorithm what to look for. It found the patterns by itself."));

// 1.3.2.3
C.push(h4("1.3.2.3  Reinforcement Learning"));
C.push(para("Reinforcement learning is the third type of Machine Learning — and it works in a completely different way from the first two. It is inspired by the way humans and animals learn from experience through trial and error. The basic idea is simple: the AI tries something. If the result is good, it receives a reward. If the result is bad, it receives a penalty. Over many thousands or millions of trials, the AI learns which actions lead to the highest rewards."));
C.push(para("Think about how you learned to ride a bicycle. Nobody gave you a list of rules. Nobody labelled your movements as correct or incorrect in advance. You just tried. You fell. You adjusted. You tried again. Gradually, through hundreds of small adjustments based on what felt stable and what made you fall, you learned to balance. Reinforcement learning uses a mathematical version of exactly this process."));
C.push(para("The most famous example of reinforcement learning is AlphaGo, built by DeepMind. Go is an ancient board game — far more complex than chess, with more possible positions than there are atoms in the observable universe. For decades, it was thought that no AI would be able to beat a top human Go player. AlphaGo trained by playing millions of games against itself. After each move, it received a reward signal based on whether that move contributed to winning or losing. Over time, it developed strategies that no human had ever discovered — and in 2016, it defeated the world champion Go player Lee Sedol 4-1."));
C.push(para("Reinforcement learning is now used in robotics, where robots learn to walk, grasp objects, and navigate environments by trial and error. It is used in recommendation systems — where an AI learns which content to show users by observing whether they click, watch, or scroll past. It is used in video game AI, where characters learn superhuman strategies by playing millions of matches. And it is increasingly used in resource management — controlling the cooling systems in data centres, managing power grids, and optimising traffic signals."));
C.push(para("In Nepal, reinforcement learning is beginning to appear in research projects at Kathmandu University and Tribhuvan University. One area of interest is traffic management for Kathmandu's notoriously congested roads. An AI trained through reinforcement learning could control traffic signals at major intersections — adjusting timing in real time based on current traffic flow to reduce congestion. The AI learns which signal patterns produce the best traffic flow by trying different strategies and measuring the result."));

C.push(wordAlert([
  ["Reinforcement learning","Machine Learning where an AI learns by trying actions and receiving rewards for good outcomes and penalties for bad ones — like learning through trial and error."],
  ["Reward","A positive signal the AI receives after making a good decision — it encourages the AI to repeat that action."],
  ["Penalty","A negative signal the AI receives after making a bad decision — it discourages the AI from repeating that action."],
  ["Agent","The AI system that takes actions in reinforcement learning — it is the 'player' trying to maximise its rewards."],
  ["Environment","The situation or world the reinforcement learning agent acts in — it could be a game board, a road network, or a factory floor."],
]));

C.push(learningAid(
  "Complete the table comparing all three types of Machine Learning.",
  ["Type","Does it use labels?","How does the AI learn?","Best for...","Nepal example"],
  [
    ["Supervised","Yes","Compares guesses to correct labels","Classification and prediction","______"],
    ["Unsupervised","______","Finds patterns with no guidance","______","Ncell customer grouping"],
    ["Reinforcement","______","______","Decision-making over time","______"],
  ],
  [
    "Bonus Q1: A hospital wants an AI to read patient blood test results and predict whether the patient has diabetes. Which type of Machine Learning should they use? Why?",
    "Bonus Q2: Daraz wants to find groups of customers who are most likely to buy electronics during the Dashain shopping season. Which type of Machine Learning would work best — and why would they choose it over the others?"
  ]
));
C.push(spacer());

C.push(qq(
  "Which type of Machine Learning does NOT require labelled training data?",
  "Supervised learning",
  "Classification",
  "Regression",
  "Unsupervised learning"
));
C.push(spacer());

C.push(reflect("The Inland Revenue Department in Nepal wants to build an AI system to identify businesses that may be underreporting their income. They have five years of tax records from thousands of businesses. However, they do not have a clear list of which businesses are dishonest — only suspicions and occasional confirmed cases. Think carefully about the three types of Machine Learning. Which type would work best here? What specific challenge does the lack of labelled fraud examples create? How might the department work around this problem?"));

C.push(topTech("AutoML — Automated Machine Learning","AutoML tools like Google AutoML and H2O.ai allow people with no coding experience to build Machine Learning models. You simply upload your data, choose what you want to predict, and the tool automatically selects and trains the best model. This technology is beginning to be used by small Nepali businesses and NGOs who need AI tools but cannot hire data scientists. This connects to Machine Learning because AutoML makes the benefits of ML accessible to anyone — not just technology experts."));

C.push(career(
  "Machine Learning engineers are the builders of the modern AI world. Every major AI product in Nepal and globally depends on professionals who understand how to train, evaluate, and deploy ML models responsibly.",
  "Machine Learning Engineer at CloudFactory Nepal",
  "CloudFactory is a Kathmandu company that prepares training data for global AI clients. A Machine Learning Engineer there collects and cleans raw data, writes labelling guidelines for data annotators, trains ML models using Python and TensorFlow, evaluates model accuracy against test data, and identifies and fixes bias in the training pipeline. They directly shape the quality of AI used by companies worldwide."
));

C.push(keyPoints([
  "Machine Learning teaches computers to find patterns from data rather than following rules written by programmers.",
  "In supervised learning, every training example has a label — the AI learns by comparing its guesses to the correct answers.",
  "In unsupervised learning, the AI finds its own patterns in data that has no labels.",
  "In reinforcement learning, the AI learns by trying actions and adjusting based on rewards and penalties.",
  "Overfitting happens when an AI learns training data too precisely and fails on real-world data.",
  "The quality and quantity of training data is the single most important factor in Machine Learning performance.",
  "All three types of Machine Learning are used in Nepal — in banking, telecom, hospitals, and government.",
]));
C.push(spacer());
C.push(new Paragraph({children:[new TextRun({text:"",font:"Arial"})],pageBreakBefore:true}));

// ═══════════════════════════════════════════════════════════════════════════
// SECTION 1.4
// ═══════════════════════════════════════════════════════════════════════════
C.push(h2("1.4  Neural Networks and Deep Learning"));
C.push(qr("1.4 — Neural Networks and Deep Learning (Theory), (Premium)"));

C.push(para("Your brain contains approximately 86 billion neurons — tiny biological cells. Each neuron connects to thousands of others through structures called synapses. When you see, hear, feel, or think, electrical signals flow across these synaptic connections in complex patterns. Those patterns of electrical activity are what create your thoughts, memories, emotions, and decisions. The human brain's network of neurons is the most sophisticated information-processing system known to science."));
C.push(para("In the 1940s, two scientists — Warren McCulloch and Walter Pitts — had an extraordinary idea. They designed a mathematical model of a single neuron. They showed that a simple mathematical unit could represent the basic behaviour of a biological neuron: receive inputs, process them, and produce an output. They asked: what if you connected many of these mathematical neurons together, the way biological neurons are connected in the brain? Could such a network think?"));
C.push(para("This question launched the field of Artificial Neural Networks (ANNs). A neural network is a computer system made up of many simple processing units called nodes or artificial neurons. These nodes are organised into layers. Data enters at the input layer. It flows through one or more hidden layers. The final output emerges from the output layer. As data flows through the layers, each node processes it slightly, passing a transformed signal to the next layer. By the time the data reaches the output layer, the network has transformed the raw input into a meaningful prediction or classification."));
C.push(para("Here is a concrete example from Nepal. Suppose a neural network is trained to classify photos of Nepali street food as either 'momo' or 'sel roti' or 'chatamari.' A photo enters the input layer as thousands of pixel values — numbers representing the colour and brightness of each pixel. The first hidden layer processes these pixels and detects simple features: edges, colour patches, brightness gradients. The second hidden layer combines these simple features into slightly more complex patterns: rounded shapes, steam rising, surface textures. The third hidden layer combines those into even more complex representations: the characteristic shape of a momo dumpling or the circular ring of sel roti. The output layer takes all of this and produces a final prediction: 'This is momo, with 97% confidence.'"));

C.push(fig("1.1 — A diagram of a three-layer neural network showing input nodes connected to hidden layer nodes connected to output nodes, with arrows showing how a food image is classified"));

C.push(wordAlert([
  ["Artificial Neural Network (ANN)","A computer system made of connected layers of simple processing units — loosely inspired by the structure of neurons in the brain."],
  ["Node (artificial neuron)","A single processing unit in a neural network that receives inputs, applies a mathematical calculation, and passes the result to the next layer."],
  ["Input layer","The first layer of a neural network — where raw data enters the system."],
  ["Hidden layer","A middle layer of a neural network between input and output — where most of the pattern-finding happens."],
  ["Output layer","The final layer of a neural network — where the prediction or decision is produced."],
  ["Deep Learning","A type of Machine Learning that uses neural networks with many hidden layers — 'deep' refers to the depth of these layers."],
]));

// 1.4.1
C.push(h3("1.4.1  How Neural Networks Learn"));
C.push(para("A freshly built neural network does not know anything. All its internal values — the weights — are set to random numbers. A weight is a number that controls how strongly one node influences the next node. If a weight is high, the connection is strong. If a weight is low or zero, the connection is weak. Initially, all weights are random, so the network makes random predictions."));
C.push(para("Training a neural network means adjusting all of its weights until its predictions are consistently accurate. This is done through a process called supervised learning. The network is shown a training example — say, a photo of momo. It makes a prediction — say, 'sel roti, 60% confidence.' That prediction is wrong. A mathematical function called the loss function measures how wrong the prediction was. A high loss means the prediction was very wrong. A low loss means it was nearly right. The goal of training is to make the loss as low as possible."));
C.push(para("Once the loss is calculated, a process called backpropagation runs through the entire network in reverse — from output layer back through the hidden layers to the input layer. It calculates how much each weight contributed to the error. Then it makes a tiny adjustment to every weight, moving each one in the direction that would reduce the loss. This adjustment is guided by a mathematical technique called gradient descent — which finds the direction of the steepest downhill slope in the loss landscape and moves in that direction."));
C.push(para("This whole process — show an example, measure the error, backpropagate, adjust all weights — happens once per training example. In a typical training run, the network processes millions of examples. Each time it sees an example, all its weights are slightly adjusted. After millions of adjustments, the weights settle into values that allow the network to make accurate predictions on data it has never seen before. This is the training process."));
C.push(para("A helpful analogy is learning archery. On your first shot, you miss the target by a metre. Your coach tells you: 'Aim three centimetres higher and slightly left.' You adjust. You shoot again. You miss by less. You adjust again. After hundreds of shots, your body learns the fine adjustments needed to hit the centre. The neural network goes through the same process — except instead of adjusting your aim, it adjusts millions of numbers called weights, and instead of hundreds of shots, it might take millions of training examples."));

C.push(wordAlert([
  ["Weight","A number in a neural network that controls how strongly one node influences another — adjusted during training to improve accuracy."],
  ["Loss function","A mathematical measure of how wrong the neural network's prediction was — the training process tries to minimise this value."],
  ["Backpropagation","The process of calculating how much each weight contributed to an error and adjusting all weights to reduce future errors — runs backwards through the network."],
  ["Gradient descent","A mathematical technique used to adjust weights in the direction that most reduces the loss — like walking downhill to find the lowest point in a valley."],
  ["Training run","The complete process of showing a neural network all its training examples and adjusting its weights until performance is satisfactory."],
]));

C.push(dyk("The neural network training process used in modern AI requires enormous computing power. Training a large language model like GPT-4 used thousands of specialised computer processors running for months and consumed as much electricity as several hundred Nepali households use in an entire year. This connects to neural networks because the sophistication of modern AI comes partly from scale — the ability to train networks with billions of weights on billions of examples, which requires resources that most countries, including Nepal, are still building access to."));

// 1.4.2
C.push(h3("1.4.2  Deep Learning: Many Layers, Many Possibilities"));
C.push(para("A neural network with just one or two hidden layers is called a shallow network. Shallow networks can learn relatively simple patterns. But many real-world tasks — recognising speech in a noisy street in Thamel, understanding the nuances of written Nepali, reading a chest X-ray for signs of tuberculosis — require the ability to find very complex patterns in data. For these tasks, shallow networks are not enough."));
C.push(para("Deep Learning solves this by using neural networks with many hidden layers — sometimes dozens or hundreds of layers. Each layer learns increasingly abstract and complex patterns. In an image recognition network, the early layers learn to detect simple edges and colours. The middle layers combine these into shapes and textures. The deeper layers combine shapes into complex objects. The final layers put it all together to make a high-level decision: 'This image contains a momo dish on a clay plate, photographed in natural light.'"));
C.push(para("The term 'deep' in Deep Learning refers to the depth of the network — the number of hidden layers. A network with 100 hidden layers is much deeper — and can learn much more complex patterns — than one with two hidden layers. Modern Deep Learning networks can have hundreds of layers and billions of weights. Training them requires powerful computers with specialised chips called GPUs (Graphics Processing Units) that can perform billions of calculations simultaneously."));
C.push(para("Deep Learning produced a cascade of breakthroughs starting in 2012. Speech recognition — the ability to accurately convert spoken words to text — went from being unreliable to near-human accuracy within a few years. Language translation went from rough and mechanical to smooth and natural. Medical image analysis — reading X-rays, MRI scans, and eye photographs — reached a level where AI systems matched or exceeded specialist doctors in certain tasks. All of these breakthroughs shared one thing: large deep neural networks trained on large datasets."));
C.push(para("In Nepal, Deep Learning is already at work. Voice assistants in Android phones used across Nepal — including in Nepali language — use deep recurrent neural networks to understand speech. Translation tools used by journalists at newspapers like The Kathmandu Post and Ratopati use deep transformer networks. AI tools being tested at BP Koirala Institute of Health Sciences use deep convolutional networks to read medical images. These are all applications of Deep Learning — the most powerful form of Machine Learning currently available."));

C.push(fig("1.2 — An illustration showing layers of a deep neural network processing a spoken word in Nepali, with each layer finding more complex patterns in the audio signal"));

C.push(wordAlert([
  ["Deep Learning","Machine Learning using neural networks with many hidden layers — capable of learning complex patterns in images, speech, and text."],
  ["Convolutional Neural Network (CNN)","A type of deep network specially designed for processing images — used in face recognition, medical imaging, and photo classification."],
  ["Recurrent Neural Network (RNN)","A type of deep network that processes sequences — used in speech recognition, language translation, and text generation."],
  ["GPU (Graphics Processing Unit)","A specialised computer chip that can perform millions of calculations simultaneously — essential for training large deep learning networks."],
  ["Transformer","A type of deep learning architecture that processes language very effectively — the technology behind ChatGPT and other language AI."],
]));

C.push(qq(
  "In a deep neural network used to recognise faces, what does the first hidden layer most likely learn to detect?",
  "Whether the face belongs to a man or woman",
  "The person's name from a database",
  "Simple edges, lines, and colour differences in the image",
  "The full identity of the person directly from the photo"
));
C.push(spacer());

C.push(reflect("A private hospital in Kathmandu is considering buying an AI system that uses Deep Learning to read chest X-rays and flag patients who may have tuberculosis. The AI was trained on 200,000 labelled X-ray images from hospitals in India. It was tested and found to be 94% accurate on the Indian test data. The hospital has 80 patients per day. Think about this carefully. Why might the AI perform differently on Nepali patients than on the Indian test data it was trained on? What tests should the hospital run before using the AI on real patients? Who should be responsible if the AI misses a diagnosis?"));

C.push(topTech("NVIDIA GPUs and AI Hardware","The explosion of Deep Learning was made possible by powerful computer chips called GPUs, made by NVIDIA. Training a large deep network on a normal computer processor would take years. On a cluster of NVIDIA GPUs, it takes days or hours. Nepal's universities and a few research companies are beginning to access GPU computing through cloud platforms like AWS and Google Cloud. This connects to deep learning because without GPU hardware — whether owned or rented — building and training deep networks is not practical."));

C.push(career(
  "Deep Learning engineers build the AI systems that are transforming healthcare, communication, and business globally. Nepal urgently needs professionals trained in this area to localise and adapt these systems for Nepali languages, data, and conditions.",
  "Deep Learning Engineer at Leapfrog Technology, Kathmandu",
  "A Deep Learning Engineer at Leapfrog Technology designs neural network architectures for client projects. They choose the right type of network (CNN, RNN, or transformer) for the task, prepare and augment training data, train the model on cloud GPU infrastructure, evaluate accuracy and bias, and deploy the trained model into the client's product. They also maintain the model over time as new data arrives."
));

C.push(keyPoints([
  "A neural network is made of layers of nodes — input, hidden, and output — that process data together to produce predictions.",
  "Weights are the numbers inside a neural network that control the strength of connections between nodes.",
  "Training adjusts all weights using backpropagation and gradient descent until the network makes accurate predictions.",
  "Deep Learning uses neural networks with many hidden layers — enabling them to learn very complex patterns.",
  "Convolutional networks are used for images; recurrent networks for sequences; transformers for language.",
  "Training large deep learning networks requires powerful GPU computers and enormous datasets.",
  "Nepal is adopting Deep Learning in healthcare, language processing, and financial services.",
]));
C.push(spacer());
C.push(new Paragraph({children:[new TextRun({text:"",font:"Arial"})],pageBreakBefore:true}));

// ═══════════════════════════════════════════════════════════════════════════
// SECTION 1.5
// ═══════════════════════════════════════════════════════════════════════════
C.push(h2("1.5  Key AI Techniques and Concepts"));
C.push(qr("1.5 — Key AI Techniques (Theory), (Premium)"));

C.push(para("You now understand the main types of AI and the basic idea of Machine Learning. In this section, we will look at several important AI techniques that appear frequently in real-world applications. Understanding these techniques will help you make sense of specific AI systems you encounter — whether in a hospital, a bank, a school, or a government office."));

// 1.5.1
C.push(h3("1.5.1  Natural Language Processing (NLP)"));
C.push(para("Language is the most natural form of human communication. We use it for everything — talking, writing, reading, persuading, teaching, negotiating, and expressing love. For most of the history of computing, language was a major barrier between humans and machines. Computers spoke in numbers and code. Humans spoke in words and sentences. Natural Language Processing — NLP — is the branch of AI dedicated to crossing that barrier."));
C.push(para("NLP gives computers the ability to read, understand, and generate human language. When you type a question into Google and receive an accurate answer, NLP is processing your question, understanding your intent, and finding the most relevant response. When your phone's keyboard predicts the next word as you type, NLP is running on your device, predicting which word you are most likely to type next based on your writing patterns and the context of your message."));
C.push(para("NLP in Nepali is particularly important and particularly challenging. Nepali is spoken by over 20 million people in Nepal and millions more in India and diaspora communities worldwide. But most AI language tools were originally built for English — the language that has the most digital text data available. Building NLP tools that work well for Nepali requires collecting large amounts of Nepali text, training models on it, and adapting the tools to handle Devanagari script and Nepali grammar structures. Researchers at Tribhuvan University and Kathmandu University are working on this challenge."));
C.push(para("Key NLP tasks include machine translation (converting text from one language to another), sentiment analysis (deciding if a review or comment is positive, negative, or neutral), text classification (categorising documents by topic), named entity recognition (identifying names of people, places, and organisations in text), and question answering (finding the answer to a question in a long document). All of these tasks are used in real applications in Nepal — from translating government documents to analysing customer feedback for businesses on Daraz."));

C.push(wordAlert([
  ["Natural Language Processing (NLP)","The branch of AI that enables computers to read, understand, and generate human language — like Nepali, English, or Hindi."],
  ["Machine translation","An NLP task where AI converts text from one language to another — like translating Nepali news to English automatically."],
  ["Sentiment analysis","An NLP task where AI decides whether a piece of text is positive, negative, or neutral — used to analyse customer reviews."],
  ["Named entity recognition","An NLP task where AI identifies the names of people, places, organisations, and dates in a piece of text."],
]));

// 1.5.2
C.push(h3("1.5.2  Computer Vision"));
C.push(para("Computer vision is the branch of AI that gives machines the ability to see — to understand and interpret images and video. Humans process visual information effortlessly. You can glance at a scene and immediately identify the people, objects, and relationships in it. Building machines that can do the same thing has been one of the hardest challenges in AI — and Deep Learning finally made it practical."));
C.push(para("A computer does not see images the way you do. For a computer, an image is a grid of numbers — each number representing the brightness or colour of one pixel. A small photo might contain a million pixels, each described by three numbers (red, green, and blue values). A computer vision AI processes these millions of numbers and extracts meaningful information from them."));
C.push(para("In Nepal, computer vision is used in several important applications. Security cameras in Kathmandu's busy intersections use computer vision to count vehicles and detect accidents. Banks use face recognition — a computer vision task — to verify customer identity at ATM machines. The NEB uses computer vision to automatically read optical mark recognition (OMR) answer sheets from national examinations. Hospitals are testing computer vision AI to read X-ray and ultrasound images."));
C.push(para("One exciting application of computer vision being developed for Nepal is agricultural disease detection. Farmers in Chitwan and Nawalparasi grow large quantities of rice, wheat, and vegetables. When crops show signs of disease, farmers need quick diagnosis to prevent the disease from spreading. A mobile app using computer vision could allow a farmer to photograph a diseased crop leaf and receive an instant diagnosis along with treatment recommendations. Projects of this kind are already being developed by agricultural researchers in Nepal."));

C.push(wordAlert([
  ["Computer vision","The branch of AI that enables machines to understand images and video — used in face recognition, medical imaging, and self-driving vehicles."],
  ["Pixel","The smallest unit of a digital image — a tiny square of colour. A typical smartphone photo has 12 million pixels."],
  ["Object detection","A computer vision task where the AI not only classifies what is in an image but also locates each object with a bounding box."],
  ["Image segmentation","A computer vision task where the AI classifies every single pixel in an image — used in medical imaging to outline tumours exactly."],
]));

// 1.5.3
C.push(h3("1.5.3  Expert Systems"));
C.push(para("Before Machine Learning became dominant, one of the most widely used forms of AI was the expert system. An expert system is an AI that uses a large database of human expert knowledge — encoded as thousands of 'if-then' rules — to make decisions in a specific domain. Expert systems do not learn from data. They apply rules given to them by human specialists."));
C.push(para("The most successful expert systems were built for medical diagnosis. In the 1970s and 1980s, a system called MYCIN was built to diagnose bacterial infections and recommend antibiotic treatments. It contained 450 rules derived from interviews with infectious disease specialists. Studies showed it recommended the right antibiotic as often as human specialists. It was an early proof that AI could match expert human performance in a narrow domain."));
C.push(para("In Nepal, expert systems are used in pharmacy software that checks for dangerous drug interactions. When a pharmacist at a Kathmandu pharmacy enters two prescriptions into the computer, the system checks them against a database of known interactions and alerts the pharmacist if the combination could be dangerous. This is an expert system — built from medical knowledge encoded as rules, not from Machine Learning."));
C.push(para("Expert systems have a major limitation: they can only handle situations that are covered by their rules. If a patient presents with an unusual combination of symptoms that was not anticipated by the experts who wrote the rules, the system may fail. This brittleness — the same weakness as Narrow AI in general — is why expert systems have been partly replaced by Machine Learning systems that can handle more complex and unexpected situations. But in situations where the rules are well-known and the domain is stable, expert systems remain reliable and useful."));

C.push(wordAlert([
  ["Expert system","An AI that makes decisions by applying a large set of 'if-then' rules written by human experts — used in medical diagnosis and legal advice."],
  ["Knowledge base","The collection of expert knowledge — encoded as facts and rules — that an expert system uses to make decisions."],
  ["Inference engine","The part of an expert system that applies the rules in the knowledge base to specific inputs to produce a conclusion."],
]));

C.push(qq(
  "A pharmacy in Kathmandu uses a software system that checks whether two medicines can be safely taken together. The system was built by encoding the knowledge of pharmacists as 'if-then' rules. What type of AI is this?",
  "Deep Learning system",
  "Reinforcement learning agent",
  "Expert system",
  "Unsupervised clustering model"
));
C.push(spacer());

C.push(reflect("A judge in a Nepali district court uses an AI expert system that analyses the details of a case and recommends a sentence. The system was built using rules from Nepal's legal code and past court decisions. The judge follows the AI's recommendation in 90% of cases without much additional thought. Think about this situation carefully. What problems could arise from a judge relying so heavily on an AI expert system? What types of cases might the AI handle well — and what types might it handle poorly? Should AI ever be used to recommend sentences in criminal cases in Nepal?"));

// 1.5.4
C.push(h3("1.5.4  Generative AI"));
C.push(para("Generative AI is one of the newest and most exciting developments in the field. It refers to AI systems that can create new content — text, images, music, code, or video — that did not exist before. Traditional AI makes decisions or classifications. Generative AI creates."));
C.push(para("The most famous example is ChatGPT. It is a large language model (LLM) — a deep neural network trained on enormous amounts of text from the internet, books, and other sources. When you ask ChatGPT a question, it does not look up an answer in a database. It generates a new answer, word by word, based on the patterns it learned during training. It is essentially predicting what words would come next in a document written by a knowledgeable human responding to your question."));
C.push(para("Other generative AI tools create images from text descriptions. DALL-E and Stable Diffusion can generate a realistic photograph of 'a market in Asan, Kathmandu, at dawn, in monsoon rain' — a scene that no photographer has ever taken. Music generation AI can compose songs in a particular style. Code generation AI like GitHub Copilot can write entire programs from a description of what the programmer wants to achieve."));
C.push(para("Generative AI is already changing how Nepali professionals work. Journalists at news portals like Setopati and Ratopati are using AI to help draft initial articles from raw data. Software developers at companies like Leapfrog Technology are using AI code generation to write more code faster. Students are using AI to help with research, translation, and essay drafting. Understanding how generative AI works — and what its limitations are — is essential for using it responsibly and effectively."));

C.push(wordAlert([
  ["Generative AI","AI that creates new content — text, images, music, code — rather than just classifying or predicting."],
  ["Large Language Model (LLM)","A very large neural network trained on enormous amounts of text — used to understand and generate human language."],
  ["Hallucination (in AI)","When an AI generates confident-sounding but completely false information — a common problem in language AI."],
  ["Prompt","The instruction or question you give to a generative AI — the quality of your prompt strongly affects the quality of the AI's response."],
  ["Prompt engineering","The skill of writing effective prompts that guide a generative AI to produce accurate, useful, and appropriate responses."],
]));

C.push(para("The biggest risk of generative AI is hallucination. Because the AI generates text word by word based on statistical patterns — rather than looking up verified facts — it can confidently produce completely false statements. A student asking ChatGPT about the history of Nepal might receive a beautifully written answer that contains invented events, wrong dates, or fictional people. The text reads naturally and sounds authoritative. But it may be incorrect. This is why every AI-generated text must be verified against reliable sources before being trusted."));

C.push(topTech("Stable Diffusion and AI Art","Stable Diffusion is an open-source image generation AI that anyone can download and run. Type 'Pashupatinath temple at sunset with monsoon clouds' and it creates a photorealistic image in seconds. Artists, designers, and advertisers worldwide are using it. Some Nepali artists and graphic designers are already using it for initial concept sketches and visual inspiration. This connects to generative AI because it shows how AI creation tools are becoming accessible to individuals and small businesses — not just large technology companies."));

C.push(learningAid(
  "Match each AI technique to its description and Nepal example. Fill in the missing cells.",
  ["AI Technique","What it does","Nepal example"],
  [
    ["Natural Language Processing","______","Translating Nepali government documents to English"],
    ["Computer vision","Understands and interprets images and video","______"],
    ["Expert system","______","Pharmacy drug interaction checker"],
    ["Generative AI","Creates new text, images, or code","______"],
    ["Machine translation","______","______"],
  ],
  [
    "Bonus Q1: A student uses ChatGPT to write an essay about the history of Kathmandu and submits it as their own work. Identify two ethical problems with this. Then identify one responsible way the student could use ChatGPT for the same assignment.",
    "Bonus Q2: Why is building NLP tools for Nepali language harder than building them for English? What specific challenges does the Devanagari script create for AI?"
  ]
));
C.push(spacer());

C.push(career(
  "AI techniques like NLP and computer vision are the building blocks of most modern AI products. Professionals who understand these techniques can choose the right tool for each problem and avoid common mistakes.",
  "NLP Engineer at a Nepali Government Digital Services Agency",
  "An NLP engineer at a government digital services office builds language AI tools for Nepali citizens. They train models to understand Nepali text in citizen applications, build chatbots that answer queries in Nepali, create translation tools for government documents, and test systems for accuracy across Nepal's many regional dialects and languages including Newari and Maithili."
));

C.push(keyPoints([
  "Natural Language Processing gives AI the ability to read, understand, and generate human language.",
  "Computer vision gives AI the ability to understand and interpret images and video.",
  "Expert systems use large sets of human-written 'if-then' rules to make decisions in a specific domain.",
  "Generative AI creates new content — text, images, music, and code — based on patterns learned from training data.",
  "Large language models like ChatGPT generate text word by word using statistical patterns — not by looking up facts.",
  "Hallucination — generating confident but false information — is the biggest risk of generative AI.",
  "Building AI tools for Nepali language is an active research priority at Nepali universities.",
]));
C.push(spacer());
C.push(new Paragraph({children:[new TextRun({text:"",font:"Arial"})],pageBreakBefore:true}));

// ═══════════════════════════════════════════════════════════════════════════
// SECTION 1.6
// ═══════════════════════════════════════════════════════════════════════════
C.push(h2("1.6  AI in Everyday Life in Nepal"));
C.push(qr("1.6 — AI in Everyday Life in Nepal (Theory), (Basic)"));

C.push(para("Nepal is in the middle of a digital transformation. Smartphones are in the hands of farmers in Chitwan, shopkeepers in Asan, students in Humla, and government workers in Singha Durbar. Broadband internet is spreading from cities to towns to rural areas. Digital payment systems are replacing cash in markets across the country. As digital systems grow, so does the use of AI that powers them. In this section, we look at how AI is already working in five key areas of Nepali life."));

// 1.6.1
C.push(h3("1.6.1  AI in Education"));
C.push(para("Nepal's education system faces significant challenges. There are not enough qualified teachers in rural areas. Class sizes are often large — 50 or 60 students per teacher in some government schools. Students in mountain districts may attend school for fewer months per year due to weather and distance. AI offers tools that could help address some of these challenges — though it also raises important questions about equity and quality."));
C.push(para("Adaptive learning platforms are one of the most promising AI applications in education. These platforms adjust the difficulty and type of exercise based on each student's performance. If a Grade 6 student in Pokhara keeps making mistakes on fraction problems, the AI notices this pattern. It provides more fraction practice, at a slightly easier level, with step-by-step hints. When the student improves, it raises the difficulty. This is personalised tutoring — the kind that wealthy families pay private tutors to provide — made available to every student on a tablet."));
C.push(para("AI chatbots for educational support are being developed for Nepali students. A student studying late at night for SEE examinations can ask the chatbot to explain the water cycle, translate a difficult English paragraph, or give them five practice questions on quadratic equations. The chatbot responds instantly, patiently, and without judgment. It does not replace the teacher — but it extends learning beyond classroom hours, which is especially valuable for students without access to private tutoring."));
C.push(para("The National Examination Board uses optical character recognition (OCR) technology — a form of computer vision — to process the printed answer sheets from national examinations faster and with fewer transcription errors. When a student fills in a bubble sheet for a multiple-choice examination, scanning software reads the marked bubbles automatically and records the score. This reduces the time between the examination and the announcement of results — which matters greatly for students waiting to know if they can enrol in their chosen college."));
C.push(para("AI is also beginning to help teachers. Platforms that analyse student performance data across a class can show a teacher which topics the majority of students are struggling with. Instead of waiting until exam results to discover that most students did not understand Chapter 5, the teacher can see this pattern in real time — from daily exercise results — and revisit the topic before it is too late. This kind of AI-assisted insight helps teachers make better instructional decisions faster."));
C.push(para("However, AI in education also creates challenges for Nepal. Many schools — particularly in Karnali Province and Sudurpashchim Province — do not have reliable electricity or internet access. AI education tools that require high-speed internet cannot reach these areas. There is a risk that AI-powered education advantages students in Kathmandu Valley and disadvantages students in remote areas — widening an existing gap rather than closing it. This is why equity must be a primary consideration in any AI education policy."));

C.push(wordAlert([
  ["Adaptive learning","An AI education tool that adjusts lesson difficulty and content based on each student's individual performance and needs."],
  ["Optical Character Recognition (OCR)","AI that reads printed or handwritten text from images and converts it to digital text — used in NEB examination processing."],
  ["Educational chatbot","An AI program that can answer students' questions and explain educational concepts in conversation — available at any time."],
]));

C.push(dyk("Khan Academy — a free online education platform used by students in Nepal and over 150 other countries — has developed an AI tutor called Khanmigo. Instead of just giving answers, it asks the student guiding questions, helping them think through the problem themselves. It was trained to encourage active thinking rather than passive answer-seeking. This connects to AI in education because it shows how AI can be designed to promote genuine learning rather than just providing quick answers that students might not truly understand."));

// 1.6.2
C.push(h3("1.6.2  AI in Healthcare"));
C.push(para("Nepal's healthcare system faces severe resource constraints. There are about 1 doctor per 1,000 people in Nepal — far below the WHO recommendation of 4.45 doctors per 1,000. Specialist doctors are concentrated in Kathmandu Valley. A patient with a complex illness in a remote district may need to travel for days to reach a specialist. AI offers tools that could extend the reach of specialist knowledge far beyond the cities where specialists live."));
C.push(para("Medical image analysis AI is one of the most developed healthcare AI applications globally. Deep convolutional neural networks can be trained to read chest X-rays, CT scans, ultrasound images, and retinal photographs with accuracy comparable to specialist doctors. In Nepal, tuberculosis remains a significant public health concern. An AI trained to detect TB in chest X-rays could help district hospitals — many of which have no radiologist on staff — screen patients more reliably and refer those who need specialist care."));
C.push(para("Eye disease detection AI is being piloted in several South Asian countries including Nepal. A patient sits in front of a special camera that photographs the retina — the back of the eye. The photo is sent to an AI system, which analyses it for signs of diabetic retinopathy (a complication of diabetes that can cause blindness), glaucoma, and macular degeneration. Results are returned within minutes, without a specialist present. This technology is particularly valuable in Terai districts where diabetes rates are high and eye specialist visits are rare."));
C.push(para("Telemedicine platforms are using AI to enhance remote consultations. A community health worker in Jumla can use a mobile app to record a patient's symptoms, take a photo of any visible signs, and measure vital signs using a smartphone-connected device. The AI analyzes this information and provides an initial assessment — flagging whether the patient needs urgent referral to a hospital, whether they can be treated locally with available medicines, or whether they should be monitored with a follow-up in three days. The community health worker — who may not be a doctor — uses the AI's guidance alongside their own training."));
C.push(para("AI is also being explored for mental health support in Nepal. Following the 2015 earthquakes, Nepal saw a significant increase in post-traumatic stress, depression, and anxiety — particularly in affected communities. There are very few mental health professionals in the country. AI chatbots that can screen for common mental health conditions, provide basic coping strategies, and recommend when to seek professional help are being developed. These are not replacements for therapy — but they can provide initial support and reduce the barrier to seeking help."));
C.push(para("Drug management AI is already used in hospital pharmacies in Kathmandu. These systems track medicine stocks, predict when supplies will run out, automatically generate reorder requests, and check prescriptions for errors or dangerous interactions. They reduce the risk of patients receiving incorrect doses and help hospitals manage their pharmaceutical inventory more efficiently — reducing both waste and shortages."));

C.push(wordAlert([
  ["Medical image analysis AI","AI trained to read medical images — like X-rays and scans — to detect signs of disease, used to extend specialist diagnostic services."],
  ["Diabetic retinopathy","A disease that damages the blood vessels in the retina due to diabetes — a leading cause of blindness that AI can detect early from retinal photos."],
  ["Telemedicine","Providing healthcare advice and services remotely using technology like phones, video calls, and AI-assisted diagnosis tools."],
  ["Community health worker","A trained local person who provides basic healthcare services in areas without doctors — increasingly supported by AI tools in Nepal."],
]));

// 1.6.3
C.push(h3("1.6.3  AI in Finance and Business"));
C.push(para("Nepal's financial sector has been transformed by digital technology in the past decade. eSewa was founded in 2009 and became Nepal's first widely used digital payment system. Today it processes millions of transactions per day — bill payments, mobile top-ups, ticket purchases, merchant payments, and money transfers. Khalti, ConnectIPS, and mobile banking apps from major commercial banks have expanded digital finance further. All of these systems rely on AI in important ways."));
C.push(para("Fraud detection is the most critical AI application in digital finance. Every time you use eSewa, an AI system checks your transaction against dozens of signals: the amount, the merchant, the time of day, your physical location, your device, and your historical pattern of use. If the transaction matches your normal behaviour — you paying your regular electricity bill at Kathmandu's NEA office at lunchtime — the AI approves it instantly. If the transaction seems unusual — a large payment to an unfamiliar merchant from a new device at 2am — the AI flags it for additional verification or blocks it immediately."));
C.push(para("Credit scoring is another growing AI application in Nepal's banking sector. Traditional credit scoring required a customer to have a long formal banking history — which excluded millions of Nepali citizens who use informal savings groups (dharas) and have no documented financial record. AI-based credit scoring can use alternative data sources: mobile phone usage patterns, utility payment regularity, social connections, and transaction history on digital payment platforms. This allows banks to extend loans to previously 'unbanked' customers who are actually reliable — growing financial inclusion while managing risk."));
C.push(para("E-commerce AI is transforming small businesses across Nepal. A shopkeeper in Bhaktapur who sells traditional Newari crafts online through Daraz benefits from AI in multiple ways. The AI recommendation engine makes sure their products appear in the feeds of customers who are likely to buy them. The AI search engine interprets customers' queries correctly even when spelled differently. The AI pricing tool monitors competitor prices and suggests when to adjust prices to stay competitive. And the AI logistics system plans the most efficient delivery routes for parcels across Nepal's challenging geography."));
C.push(para("Stock market AI is being used on platforms like Mero Lagani, which provides data and analysis for Nepal's stock exchange (NEPSE). AI tools analyse historical price data, trading volumes, news sentiment, and financial reports to identify investment patterns and risks. Individual investors and institutional funds use these AI insights to make more informed trading decisions. AI financial analysis tools have democratised access to sophisticated market analysis — making data-driven investment insights available to ordinary Nepali investors, not just professional traders."));

C.push(wordAlert([
  ["Digital payment system","A platform that allows money to be transferred electronically using phones or the internet — like eSewa, Khalti, and ConnectIPS in Nepal."],
  ["Credit scoring","An AI process that evaluates a person's likelihood of repaying a loan, using their financial history and other data to produce a risk score."],
  ["Financial inclusion","Ensuring that all people — including those without formal bank accounts — have access to basic financial services."],
  ["NEPSE","Nepal Stock Exchange — Nepal's national stock market where shares of companies are bought and sold."],
]));

// 1.6.4
C.push(h3("1.6.4  AI in Government and Public Services"));
C.push(para("Nepal's government is committed to digital transformation through the Digital Nepal Framework. This plan involves moving government services online, making them faster, more transparent, and more accessible to citizens across the country. AI is a key part of this transformation — enabling automation, analysis, and personalisation at a scale that human workers alone could not manage."));
C.push(para("The Nagarik App is Nepal's flagship government mobile application. Citizens can use it to access services including vital registration (birth, marriage, and death certificates), driving licence applications, citizenship certificate renewals, land ownership verification, and tax payment. AI features within the app or connected to it help guide citizens to the right service, process document images submitted by citizens, and flag applications that may have errors or missing information before they reach a human official."));
C.push(para("Revenue collection is an area where AI offers significant benefits for Nepal. The Inland Revenue Department uses AI to analyse tax submissions and identify patterns that suggest underreporting. When a business's declared income is inconsistent with its electricity consumption, staff counts, or digital payment transaction volume, the AI flags it for a closer human review. This does not mean the business is guilty — but it prioritises audit resources toward the cases most likely to reveal genuine tax evasion."));
C.push(para("Nepal's Department of Hydrology and Meteorology (DHM) has been one of the most active government users of AI. Nepal is one of the world's most disaster-prone countries — with frequent floods, landslides, and glacial lake outburst floods (GLOFs) during the monsoon season. AI models trained on decades of rainfall, river level, soil saturation, and glacier data now power Nepal's flood early warning systems. These systems can send automated SMS warnings to communities at risk several hours before a flood arrives — giving people time to evacuate. These warnings have already saved lives in districts across Koshi and Gandaki provinces."));
C.push(para("Smart traffic management is being piloted in Kathmandu. AI camera systems at key intersections in Baneshwor and Maitighar count vehicles, detect accidents, and measure traffic speed. The data feeds into a traffic control centre where AI algorithms suggest optimal signal timing changes to reduce congestion. Compared to fixed-timer traffic signals, AI-adaptive signals can reduce waiting time at busy intersections by up to 30%. For a city as congested as Kathmandu, this is a significant quality-of-life improvement."));

C.push(wordAlert([
  ["Digital Nepal Framework","Nepal's national policy for transforming government and economic services through digital technology, including AI."],
  ["Nagarik App","Nepal's government mobile application that allows citizens to access public services digitally."],
  ["GLOF (Glacial Lake Outburst Flood)","A sudden large flood caused when a glacial lake breaks through its natural dam — a major disaster risk in Nepal's Himalayan regions."],
  ["Flood early warning system","An AI system that monitors rainfall, river levels, and weather data to predict floods and send warnings to at-risk communities in advance."],
]));

// 1.6.5
C.push(h3("1.6.5  AI in Agriculture and Environment"));
C.push(para("Agriculture employs about two-thirds of Nepal's working population. Yet Nepali farmers face enormous challenges: unpredictable monsoon rains, crop diseases, soil degradation, market price volatility, and lack of access to expert agricultural advice. AI is beginning to offer tools that can help farmers make better decisions — even without access to an agricultural expert."));
C.push(para("Crop disease detection using computer vision is one of the most promising agricultural AI applications for Nepal. A farmer in Nawalparasi photographs a diseased rice plant leaf using their smartphone. The app sends the image to an AI system trained on thousands of labelled images of rice diseases. Within seconds, the AI responds: 'This looks like bacterial leaf blight — here are the recommended treatments.' The farmer no longer needs to wait for an agricultural officer to visit their field. They get immediate, actionable advice."));
C.push(para("Precision weather forecasting using Machine Learning is directly relevant to Nepal's farming calendar. Traditional farming in Nepal followed the Bikram Sambat calendar — planting after a certain festival, harvesting before another. But as climate change makes monsoon patterns less predictable, this calendar-based approach is becoming less reliable. ML weather models that can predict local rainfall at the level of individual villages — rather than just district averages — give farmers the information they need to decide exactly when to plant, irrigate, or harvest."));
C.push(para("Environmental monitoring AI is being used to track deforestation in Nepal's forests, glacier retreat in the Himalayas, and water quality in rivers. Satellite images taken every few days are processed by computer vision AI that automatically detects changes — new areas of forest cleared, glaciers that have retreated since last year's image, rivers whose colour suggests high pollution levels. This gives environmental authorities real-time information about ecosystem health that would take years to collect through traditional field surveys."));
C.push(para("Market price prediction AI helps farmers decide when to sell their produce. A smallholder farmer in Chitwan with a harvest of tomatoes faces a key decision: should they sell today at the current market price, or wait for prices to rise? An AI model trained on historical tomato price data from Kalimati vegetable market in Kathmandu — combined with data on the current supply, import trends, and weather forecasts — can give the farmer a prediction of whether prices are likely to rise or fall in the next two weeks. This kind of market intelligence, previously only available to large agricultural corporations, is becoming accessible to small farmers through mobile apps."));

C.push(fig("1.3 — An illustration showing a smartphone camera photographing a diseased rice leaf, with the image being processed by an AI model and a treatment recommendation appearing on the screen"));

C.push(reflect("Imagine you are a technology entrepreneur in Kathmandu. You want to build an AI app that helps small farmers in rural Nepal improve their crop yields and income. You have identified three possible AI features to include: (1) crop disease detection from photos, (2) local weather prediction, (3) market price prediction for crops. Most farmers in your target area have basic smartphones but unreliable internet. Think carefully about the challenges of building AI tools for low-connectivity environments. Which features would work offline? Which ones require internet? How would you prioritise these three features — and why?"));

C.push(topTech("Remote Sensing AI for Nepal's Himalayas","International organisations like ICIMOD (the International Centre for Integrated Mountain Development), based in Kathmandu, use AI to analyse satellite images of the Himalayas. Their AI systems track glacier retreat, monitor glacial lake sizes, predict GLOF risks, and map land use changes across the Hindu Kush-Himalayan region. This connects to AI in environment because it shows how AI is being used to address some of Nepal's most critical environmental challenges at a scale that would be impossible with human observers alone."));

C.push(career(
  "Nepal's agriculture, environment, and public health sectors desperately need professionals who can build and deploy AI tools adapted to Nepali conditions — low connectivity, diverse terrain, and multiple languages.",
  "Agricultural AI Specialist at the Ministry of Agriculture and Livestock Development",
  "An agricultural AI specialist designs AI tools for Nepali farmers. They collect training data from agricultural research stations, work with farmers to build crop disease image datasets labelled by local agronomists, develop mobile-first AI apps that work offline, test tools with real farmers in the field, and present results to policy makers to guide investment in agricultural technology."
));

C.push(keyPoints([
  "AI is used across education, healthcare, finance, government, and agriculture in Nepal.",
  "Adaptive learning AI provides personalised tutoring that was previously only available through private teachers.",
  "Medical image analysis AI can extend specialist diagnostic services to areas without radiologists or specialist doctors.",
  "eSewa and Khalti use AI fraud detection to protect millions of digital transactions every day.",
  "Nepal's flood early warning systems use AI to predict floods hours in advance, saving lives in disaster-prone areas.",
  "Agricultural AI tools help farmers detect crop diseases, predict weather, and plan market sales.",
  "Equity is a major concern — AI benefits must reach remote and rural areas, not only urban Nepal.",
]));
C.push(spacer());
C.push(new Paragraph({children:[new TextRun({text:"",font:"Arial"})],pageBreakBefore:true}));

// ═══════════════════════════════════════════════════════════════════════════
// SECTION 1.7
// ═══════════════════════════════════════════════════════════════════════════
C.push(h2("1.7  Benefits and Risks of AI"));
C.push(qr("1.7 — Benefits and Risks of AI (Theory), (Basic)"));

C.push(para("Every powerful technology carries both promise and peril. The wheel made travel faster — but also made war chariots possible. The internet connected the world — but also enabled cybercrime, misinformation, and surveillance. Artificial Intelligence is no different. It offers transformative benefits that could improve millions of Nepali lives. And it carries serious risks that every citizen, professional, and policymaker needs to understand. In this section, we examine both sides honestly."));

// 1.7.1
C.push(h3("1.7.1  Benefits of AI"));
C.push(para("The speed advantage of AI is one of its most immediately valuable benefits. A human doctor checking chest X-rays can read about 80 images on a good day before fatigue reduces accuracy. An AI system can read 50,000 X-rays in the same time, with consistent accuracy throughout. This is not about replacing the doctor. It is about extending their capacity. In a country like Nepal where there are very few radiologists outside Kathmandu, AI can make specialist-level screening available in every district hospital."));
C.push(para("AI never tires and never has a bad day. Human performance varies. A fraud analyst at an eSewa office works diligently in the morning but may miss suspicious signals at 4pm after eight hours of concentration. An AI fraud detection system checks every transaction with the same level of attention at all hours. This consistency is enormously valuable in high-stakes applications — financial monitoring, medical screening, safety systems — where a moment of human inattention could have serious consequences."));
C.push(para("AI can process and find patterns in data at a scale no human team could match. Nepal generates millions of data points every day from weather stations, hospital records, financial transactions, agricultural yields, and government service requests. A team of human analysts, even working for years, could not process all of this and find the patterns within it. AI can process all of it in hours — finding correlations, predicting outcomes, and identifying anomalies that would otherwise remain invisible."));
C.push(para("AI enables personalisation at scale. Before AI, personalised services were a luxury available only to wealthy clients. A private banker who knew your financial goals and customised advice for your specific situation. A private tutor who adjusted lessons to your learning style. AI makes this kind of personalisation available to everyone. Every student using an adaptive learning app gets a lesson tailored to their specific gaps. Every user of a health app gets recommendations based on their specific risk profile. Scale personalisation is one of AI's most democratising potential benefits."));
C.push(para("AI can help Nepal address some of its most serious structural challenges. The shortage of specialists in remote areas, the difficulty of reaching vulnerable communities with government services, the challenge of monitoring a vast and geographically complex environment — all of these problems are ones where AI can provide partial but significant solutions. A mobile health AI that gives a community health worker specialist-level guidance on rare diseases does not solve the doctor shortage. But it saves lives that would otherwise be lost."));
C.push(para("Economic productivity gains from AI could significantly accelerate Nepal's development. Businesses that use AI to automate repetitive tasks, analyse market trends, optimise supply chains, and improve customer service can operate more efficiently and competitively. As Nepal's private sector grows, AI adoption will be a key factor in whether Nepali companies can compete with international players — particularly in sectors like technology services, financial services, agriculture, and tourism."));

// 1.7.2
C.push(h3("1.7.2  Risks of AI"));
C.push(para("AI bias is one of the most serious and most discussed risks of AI. Bias occurs when an AI makes systematically unfair decisions that disadvantage certain groups of people. Bias in AI almost always originates in the training data. If the data used to train a loan approval AI reflects historical discrimination — for example, if people from certain ethnic communities or certain geographical districts were historically denied loans at higher rates — then the AI may learn to repeat this discrimination. It would give lower credit scores to applicants from those backgrounds — not because of any rule telling it to discriminate, but because it found that pattern in the data and applied it."));
C.push(para("The consequences of AI bias can be severe and widespread. A biased hiring AI might reject qualified candidates based on factors correlated with gender or caste. A biased healthcare AI might provide lower-quality recommendations to patients from rural areas if it was trained mostly on data from urban hospitals. A biased law enforcement AI might target certain communities more than others. In Nepal, where social equity and inclusion are ongoing challenges, AI systems that amplify existing inequalities are a serious concern."));
C.push(para("Hallucination — the tendency of generative AI to confidently produce false information — is a risk that affects anyone who uses AI language tools. A student who uses ChatGPT to research the history of Nepal's federal system may receive a polished, authoritative-sounding essay with wrong dates, invented events, and misattributed quotes. A professional who uses an AI tool to draft a legal document may receive text that cites laws that do not exist. Because the AI produces text that reads naturally and confidently, it is easy to miss the errors. Always verify AI-generated information against reliable sources."));
C.push(para("Privacy erosion is a growing risk as AI systems collect more and more personal data. Every interaction with a digital service generates data — what you bought, where you went, who you called, what you searched for, how fast you drove. AI systems that analyse all of this data can build extraordinarily detailed profiles of individuals. These profiles have legitimate uses — personalising services, detecting fraud, improving public health. But they can also be misused — by companies that sell data to advertisers, by governments that monitor political dissidents, or by criminals who steal data to commit identity fraud. Nepal's data protection laws are still developing, and citizens have limited ability to know what data is collected about them and how it is used."));
C.push(para("Job displacement is a concern that generates significant debate. Some economists predict that AI will automate many routine tasks currently done by humans — data entry, document processing, basic customer service, routine medical diagnosis, and financial reporting. In Nepal, where many young people are entering the workforce every year, a rapid reduction in routine job opportunities could cause significant economic disruption. Other economists argue that AI will also create new types of jobs — AI trainers, model evaluators, AI maintenance specialists, and new professional roles that do not yet exist. The reality is probably somewhere between these extremes, but the transition will require careful planning and investment in education."));
C.push(para("Misinformation and deepfakes are a risk that affects democratic society. Generative AI can now create realistic fake videos — called deepfakes — of real people saying things they never said. It can generate fake news articles, fake photographs, and fake audio recordings that are convincing enough to fool most people. In Nepal's active and growing social media environment, deepfakes and AI-generated misinformation could be used to spread false political narratives, damage the reputations of public figures, or incite social unrest. Media literacy — the ability to critically evaluate digital content — is an essential skill for every Nepali citizen in the AI age."));
C.push(para("Dependency and de-skilling are subtler but important risks. When AI tools handle complex tasks automatically, the human professionals who used to perform those tasks may gradually lose the skills to do them without AI assistance. A doctor who relies entirely on an AI diagnostic system and stops exercising their own diagnostic reasoning may become a worse doctor — more dependent on the AI and less able to catch the cases where the AI is wrong. A journalist who always uses AI to draft initial articles may gradually lose their ability to write independently. Maintaining human expertise and judgment alongside AI tools is an important challenge for every profession."));

C.push(cmpTable(
  ["Benefit","Example in Nepal","Risk","Example in Nepal"],
  [
    ["Speed & consistency","AI reads 50,000 X-rays per day","AI bias","Loan AI unfairly rejects applicants from certain districts"],
    ["24/7 availability","eSewa fraud AI monitors all night","Hallucination","ChatGPT gives wrong historical facts about Nepal"],
    ["Pattern discovery","DHM AI finds flood patterns in 30 years of data","Privacy erosion","Apps collect location data without clear consent"],
    ["Personalisation at scale","Adaptive learning for every SEE student","Job displacement","Data entry jobs reduced as AI automates form processing"],
    ["Reaches remote areas","AI health tool guides CHWs in Jumla","Deepfakes & misinformation","Fake video of politician spread before an election"],
    ["Economic productivity","Daraz AI helps small sellers reach more buyers","Dependency & de-skilling","Doctors lose diagnostic skills from over-relying on AI"],
  ]
));
C.push(spacer());

C.push(qq(
  "A student asks an AI chatbot about the 2015 Nepal earthquake and receives a confidently written answer stating that the epicentre was in Kathmandu Valley. This is factually wrong. Which AI risk does this illustrate?",
  "AI bias",
  "Deepfake",
  "Job displacement",
  "Hallucination"
));
C.push(spacer());

C.push(reflect("Imagine a large Nepali bank introduces an AI system that automatically approves or rejects loan applications with no human review. The bank says the AI is 96% accurate — meaning it correctly approves or rejects 96 out of every 100 applications. A small business owner in Bhaktapur applies for a business loan and is rejected by the AI. She believes the rejection is wrong. She cannot find out why the AI rejected her, and there is no human she can appeal to. Think about which risks of AI this scenario illustrates. What rules should the government of Nepal put in place to protect citizens when AI makes decisions that affect their financial lives?"));

C.push(topTech("AI Deepfake Detection","As deepfake videos become more realistic and easier to create, technology companies are building AI tools specifically to detect them. Microsoft, Adobe, and several research universities have created deepfake detection systems that analyse digital videos for subtle signs of AI manipulation. Nepal's Election Commission and media organisations are beginning to discuss how to use these tools before major elections. This connects to AI risks because deepfake detection is one important part of protecting democratic processes from AI-powered misinformation."));

C.push(career(
  "Understanding AI risks is essential for any professional who influences how organisations use technology. Ignoring risks leads to harms that damage organisations, citizens, and trust in technology.",
  "Cybersecurity and AI Risk Analyst at Mercantile Communications Nepal",
  "Mercantile Communications manages Nepal's internet infrastructure and domain registration. A cybersecurity and AI risk analyst there monitors AI-related threats to Nepal's digital systems — including deepfake-based fraud, AI-powered phishing attacks, and privacy violations by poorly designed AI systems. They advise organisations on risk mitigation, write security guidelines, and respond to AI-related incidents."
));

C.push(keyPoints([
  "AI offers major benefits including speed, consistency, 24/7 availability, pattern discovery, and personalisation at scale.",
  "AI bias occurs when training data reflects historical discrimination, causing the AI to repeat unfair decisions.",
  "Hallucination — AI confidently generating false information — is the biggest risk of language AI tools.",
  "Privacy erosion occurs when AI systems collect and use personal data without clear consent or oversight.",
  "Job displacement may affect routine tasks, but AI also creates new job categories that do not yet exist.",
  "Deepfakes — AI-generated fake videos and audio — pose a risk to democratic discourse and personal reputation.",
  "Media literacy and critical evaluation of AI outputs are essential skills for every Nepali citizen.",
]));
C.push(spacer());
C.push(new Paragraph({children:[new TextRun({text:"",font:"Arial"})],pageBreakBefore:true}));

// ═══════════════════════════════════════════════════════════════════════════
// SECTION 1.8
// ═══════════════════════════════════════════════════════════════════════════
C.push(h2("1.8  Ethics of Artificial Intelligence"));
C.push(qr("1.8 — AI Ethics (Theory), (Premium)"));

C.push(para("Ethics is the study of right and wrong — of how we should behave and what values should guide our decisions. When powerful technologies enter society, they do not just create technical questions. They create moral questions. Whose values does the technology reflect? Who benefits and who is harmed? Who makes the decisions — and are those decisions just? Artificial Intelligence raises all of these questions in urgent and practical ways."));
C.push(para("AI ethics is not a subject for philosophers in universities. It is a subject for everyone — for the young person choosing whether to use an AI tool to complete their homework, for the nurse deciding how much to trust an AI diagnosis, for the judge deciding whether to use an AI sentencing recommendation, and for the citizen deciding how to vote on a law about AI surveillance. Ethical thinking about AI requires no technical expertise. It requires the same human capacities that people have always needed to navigate moral complexity: empathy, fairness, honesty, and critical thought."));

// 1.8.1
C.push(h3("1.8.1  Fairness in AI"));
C.push(para("A fair AI system gives all people the same quality of treatment regardless of their gender, caste, ethnicity, religion, income, or geographical location. Fairness sounds simple as a principle. But achieving it in practice is genuinely difficult. The challenge begins with data. Most AI systems learn from historical data — and history is full of unfairness. If historical hiring data shows that women were less likely to be promoted in certain industries, an AI trained on that data will learn that women are less promotable — and will discriminate against them in the future. The AI has not been told to discriminate. It has simply learned the patterns in the data."));
C.push(para("In Nepal, fairness in AI is inseparable from Nepal's broader social challenges. Nepal's history includes significant discrimination based on caste, ethnicity, gender, and geography. If AI systems are trained on data that reflects these historical inequalities, they will reproduce and potentially amplify them. An AI admission system trained on data from Kathmandu schools may systematically disadvantage students from Madhesi or Janajati communities. An AI loan system trained on urban financial data may unfairly reject rural smallholders. These are not hypothetical risks — they are the predictable result of building AI systems without explicitly testing for fairness."));
C.push(para("Testing for fairness requires comparing an AI system's outcomes across different groups. If an AI loan system approves loans for 80% of applicants from one district but only 40% of applicants from another district with similar financial profiles, that disparity demands investigation. Is there a genuine financial reason for the difference? Or is the AI reproducing historical bias? This kind of fairness auditing is a required part of responsible AI development — and in many countries, it is becoming a legal requirement."));

C.push(wordAlert([
  ["Fairness (in AI)","The principle that an AI system should treat all people equally regardless of gender, caste, income, or location — unless differences are genuinely and fairly relevant."],
  ["Fairness audit","A systematic review of an AI system's decisions across different groups to check for patterns of discrimination."],
  ["Disparate impact","When an AI system produces different outcomes for different groups even without any explicitly discriminatory intent — often caused by biased training data."],
]));

// 1.8.2
C.push(h3("1.8.2  Transparency and Explainability"));
C.push(para("Transparency means being open about how a system works. A transparent AI system can explain, in terms that humans can understand, why it made a particular decision. This principle is sometimes called explainability. If an AI denies you a loan, you have the right to know why. If an AI flags your X-ray as showing a suspicious shadow, you — and your doctor — have the right to understand what the AI saw and why it drew that conclusion."));
C.push(para("The challenge of transparency is that many modern AI systems — particularly large deep neural networks — are not inherently explainable. A deep network with 100 million weights processing an image through 50 layers makes decisions through a process that is mathematically correct but humanly incomprehensible. Even the engineers who built the network cannot fully explain in plain language exactly why it classified a particular image as 'tumour' rather than 'benign tissue.' This is called the black box problem — the decision comes out, but the reasoning is invisible."));
C.push(para("The black box problem creates real difficulties in high-stakes applications. When an AI makes a medical decision, a credit decision, or a legal recommendation, the people affected by that decision deserve an explanation they can understand and challenge. Scientists are actively working on a field called explainable AI (XAI) — developing techniques that make complex models more transparent. One approach is to highlight which parts of an input most influenced the decision: for an image classifier, showing which pixels most strongly drove the classification. For a loan model, showing which specific financial factors most heavily influenced the rejection."));
C.push(para("Nepal's developing data and AI governance framework is beginning to address transparency requirements. Government departments are being encouraged to use AI systems that can explain their decisions, particularly in areas like scholarship selection, benefit distribution, and tax audit prioritisation. When government AI cannot explain itself, citizens have no ability to appeal decisions they believe are unjust — which undermines democratic accountability."));

C.push(wordAlert([
  ["Transparency (in AI)","The principle that an AI system should be able to explain its decisions clearly to the people affected by them."],
  ["Explainable AI (XAI)","A field of AI research focused on developing techniques that make complex AI decisions understandable to humans."],
  ["Black box problem","When an AI system makes decisions through a process so complex that even its creators cannot explain exactly why a specific decision was made."],
  ["Right to explanation","The principle that a person affected by an AI decision has the right to understand why that decision was made — increasingly recognised in law internationally."],
]));

// 1.8.3
C.push(h3("1.8.3  Accountability"));
C.push(para("Accountability means that someone is responsible for the decisions and outcomes of an AI system. When an AI causes harm — a wrong medical diagnosis, an unfair loan rejection, a wrongful accusation — there must be a clear answer to the question: who is responsible? The accountability chain should be clear before any AI system is deployed in a context where it can affect people's lives."));
C.push(para("Accountability in AI is genuinely complex because AI systems involve many parties. The company that built the AI model. The organisation that deployed it. The data scientists who trained it. The managers who decided to use it. And in some cases, the AI system itself — which made the actual decision. Current legal systems were designed for human actors. They are not well adapted to attributing responsibility to AI systems or to the multiple parties in the AI supply chain."));
C.push(para("In Nepal, accountability for AI is an emerging legal question. When eSewa's fraud detection AI blocks a legitimate transaction, causing a customer to be unable to pay for medicines for their child, who is responsible for the harm? When a government scholarship AI rejects a qualified student from a disadvantaged background, who answers for that decision? These are not hypothetical — these types of events happen wherever AI is deployed. Nepal's legal and regulatory framework needs to develop clear answers before AI is used in more high-stakes public services."));

// 1.8.4
C.push(h3("1.8.4  Privacy and Consent"));
C.push(para("Privacy is the right to control information about yourself. In the context of AI, privacy means the right to know what data about you is being collected, how it is being used, who can see it, and how long it is kept. Consent is the principle that people should actively agree to have their data collected — and that this agreement should be informed (they understand what they are agreeing to) and freely given (they are not coerced or misled)."));
C.push(para("In practice, privacy and consent are widely violated in the digital world. Many apps and services in Nepal collect extensive data — location history, contact lists, browsing behaviour, purchasing patterns — with consent forms written in legal language that most users do not read or fully understand. The data is often used to train AI models, shared with third-party companies, or stored indefinitely. Citizens who use these services have little practical ability to know what is happening to their data."));
C.push(para("Nepal's Electronic Transactions Act and its developing data protection legislation are beginning to address these issues. But legal protection lags far behind technological capability. Young people in Nepal who are becoming heavy users of digital services need to develop personal data literacy — understanding what information they share, with which services, and what the implications are. This is not just a legal matter. It is a matter of personal safety and dignity."));

// 1.8.5
C.push(h3("1.8.5  Safety and Reliability"));
C.push(para("A safe AI system does what it is supposed to do, reliably, without causing unintended harm. Safety is straightforward as a principle but complex in practice. An AI system might work perfectly in testing and fail catastrophically in real-world deployment. This can happen because the real world contains situations that the training data did not include. It can happen because the system is used in ways its designers did not anticipate. It can happen because the system is manipulated by people who want to fool it."));
C.push(para("Adversarial attacks are a safety risk unique to AI systems. An adversarial attack involves making tiny, carefully calculated changes to an input that cause an AI to make a wrong decision — changes that would be completely invisible to a human but that exploit weaknesses in the AI's pattern-recognition. A stop sign with a few small stickers placed precisely can fool a self-driving vehicle's computer vision into classifying it as a yield sign. A slight change to a few pixels in a medical image can flip an AI's diagnosis from 'healthy' to 'cancer.' These attacks highlight that AI systems can have very different vulnerabilities from human experts."));

C.push(wordAlert([
  ["Safety (in AI)","The principle that an AI system must reliably do what it is designed to do without causing unintended harm to people or systems."],
  ["Adversarial attack","A deliberate attempt to fool an AI system by making carefully crafted small changes to its input — changes invisible to humans but highly effective at causing AI errors."],
  ["Consent (in data use)","The principle that people must actively and informedly agree to have their personal data collected and used."],
  ["Data literacy","The ability to understand what digital data is collected about you, how it is used, and what rights you have over it."],
]));

// 1.8.6
C.push(h3("1.8.6  The Five Principles of Responsible AI"));
C.push(para("Organisations around the world — including the United Nations, the European Union, and national governments — have developed guidelines for responsible AI. These guidelines converge on five core principles. Every AI system that makes decisions affecting people's lives should be evaluated against all five of these principles before it is deployed — and regularly reviewed against them during its operation."));

C.push(cmpTable(
  ["Principle","Core meaning","What violation looks like","Nepal example of good practice"],
  [
    ["Fairness","AI must treat all people equally and not discriminate based on background","Loan AI gives lower scores to Madhesi applicants without financial justification","Bank tests AI outcomes across all districts and corrects disparities before deployment"],
    ["Transparency","AI must be able to explain its decisions to affected people","Scholarship AI rejects students with no explanation available","Government AI shows students exactly which criteria affected their scholarship score"],
    ["Privacy","AI must protect personal data and only collect what is necessary","Health app sells patient data to insurance companies without consent","Hospital AI uses only anonymised data and publishes its data policy clearly"],
    ["Accountability","Someone must be responsible when AI causes harm","No one accepts responsibility when AI fraud detection wrongly blocks a medical payment","eSewa publicly names the team responsible for AI decisions and provides a clear appeal process"],
    ["Safety","AI must work reliably and not cause unintended harm","Medical AI deployed in rural Nepal without testing on local patient data fails badly","DHM tests flood prediction AI on 10 years of Nepal-specific data before using it for real warnings"],
  ]
));
C.push(spacer());

C.push(qq(
  "A government AI in Nepal automatically selects students for scholarship programmes, but no one can explain exactly why certain students were rejected. Which principle of responsible AI has been most clearly violated?",
  "Safety",
  "Fairness",
  "Transparency",
  "Privacy"
));
C.push(spacer());

C.push(reflect("Nepal's Ministry of Home Affairs is considering using an AI facial recognition system at all major bus stations — Kathmandu, Pokhara, and Butwal. The system would scan the faces of all travellers and match them against a database of wanted criminals. The government says this will improve public safety. Critics say it will violate the privacy of millions of innocent citizens and might produce false matches that could lead to wrongful detention. Think through all five principles of responsible AI. Which principles does this proposal satisfy? Which does it violate? What changes would you recommend before the system is deployed?"));

C.push(topTech("The EU AI Act","The European Union passed the world's first comprehensive AI law in 2024 — the EU AI Act. It classifies AI systems by risk level and bans certain types of AI entirely (like mass surveillance without a warrant). It requires that high-risk AI in areas like healthcare, employment, and government must be transparent, tested for bias, and subject to human oversight. Nepal's government is studying this law to develop its own AI governance framework. This connects to AI ethics because the EU AI Act shows how a society can translate ethical principles into enforceable legal rules."));

C.push(career(
  "AI ethics expertise is one of the fastest-growing professional specialisations globally. Nepal needs experts who can bridge the gap between technical AI capability and the human values that must guide its use.",
  "AI Ethics Researcher at Kathmandu University's School of Engineering",
  "An AI ethics researcher at Kathmandu University studies how AI systems affect different communities in Nepal. They run fairness audits on AI tools used in Nepali banks and hospitals, publish research on algorithmic bias in Nepali data systems, advise government agencies on responsible AI deployment, and teach the next generation of AI engineers to think about the ethical dimensions of their work."
));

C.push(keyPoints([
  "AI ethics asks whether an AI system is right, fair, honest, transparent, and safe — not just whether it works technically.",
  "Fairness means AI treats all people equally regardless of caste, gender, income, or geographical location.",
  "Transparency means an AI can explain its decisions in terms that affected people can understand and challenge.",
  "The black box problem — AI making decisions too complex to explain — is a major challenge in high-stakes applications.",
  "Accountability means a clear person or organisation is responsible when an AI system causes harm.",
  "Privacy and consent require that data is collected with people's informed agreement and protected from misuse.",
  "The five principles of responsible AI are fairness, transparency, privacy, accountability, and safety.",
]));
C.push(spacer());
C.push(new Paragraph({children:[new TextRun({text:"",font:"Arial"})],pageBreakBefore:true}));

// ═══════════════════════════════════════════════════════════════════════════
// SECTION 1.9
// ═══════════════════════════════════════════════════════════════════════════
C.push(h2("1.9  Practical AI: Decision Trees in Depth"));
C.push(qr("1.9 — Decision Trees (Practical), (Basic)"));

C.push(para("You have learned the theory of AI — what it is, how machines learn, and what ethical principles should guide it. Now it is time to put that knowledge into practice. In this section, we will explore one of the most visually clear and practically useful tools in Machine Learning: the decision tree. By the end of this section, you will be able to build, trace, and evaluate a real decision tree — and understand exactly how it connects to the broader world of AI."));
C.push(para("A decision tree is exactly what its name suggests: a tree-shaped diagram that represents a series of decisions. It starts at the top with one question — called the root node. Each possible answer to that question leads to a new question — a branch node. Answering enough questions eventually leads to a final decision — called a leaf node. The leaf node is the AI's recommendation or classification."));
C.push(para("Decision trees are trained using supervised learning. You give the algorithm labelled training data. It analyses the data and determines which question to ask first (at the root), which questions to ask second (at the branch nodes), and when enough questions have been asked to make a reliable prediction (at the leaf nodes). The algorithm chooses questions that most effectively separate the different outcomes in the training data."));
C.push(para("One of the most important features of decision trees is that they are fully explainable. Unlike a deep neural network where the reasoning is hidden inside millions of weights, a decision tree lays out every step of its reasoning visibly. You can trace the path from the root node to any leaf node and see exactly which questions were asked and how they were answered. This makes decision trees ideal for use in healthcare, legal, and government applications where explainability is essential."));

C.push(wordAlert([
  ["Decision tree","A Machine Learning model shaped like a tree — it makes decisions by asking a series of questions and following branches based on the answers."],
  ["Root node","The first question at the top of a decision tree — the starting point for every decision."],
  ["Branch node","A question in the middle of a decision tree — reached by following a branch from a previous question."],
  ["Leaf node","The final answer or decision at the end of a branch in a decision tree — the output of the classification."],
  ["Splitting criterion","The rule used to choose which question to ask at each node — a good criterion most effectively separates different outcomes."],
]));

// 1.9.1
C.push(h3("1.9.1  Building a Decision Tree: Step by Step"));
C.push(para("Let us build a decision tree for a practical Nepali scenario. A school in Lalitpur wants to build an AI tool to help the school health worker quickly decide what action to take when a student says they are feeling unwell. The health worker is not a doctor — they need clear guidance to make good initial decisions."));
C.push(para("First, we need training data. The school nurse collects records of 200 previous cases of students who came to her office feeling unwell. For each case, she records: Does the student have a fever above 38°C? Is the student vomiting? Does the student have a headache? Has the student eaten today? And what was the right action — Send home, Rest in sick room, Drink water and return to class, or Refer to hospital?"));
C.push(para("The decision tree algorithm analyses all 200 cases and finds which question most effectively separates the four possible outcomes. It finds that 'Does the student have a fever above 38°C?' is the most powerful first question — students with high fevers almost always need to be sent home or referred to hospital, while students without fever are almost always managed in school. This becomes the root node."));
C.push(para("Among students with fever, the next most useful question is: 'Is the student also vomiting?' Students with both fever and vomiting are much more likely to need hospital referral. Students with fever but no vomiting are usually sent home. Among students without fever, the most useful next question is 'Has the student eaten today?' Students who have not eaten and feel unwell almost always improve after eating and drinking water."));

C.push(fig("1.4 — A full decision tree diagram for school health triage: root node 'Fever above 38°C?', branching through 'Vomiting?', 'Headache?', 'Eaten today?', reaching four types of leaf nodes"));

C.push(practical(
  "Build and Trace a School Health Decision Tree",
  [
    "Take a clean sheet of A4 paper. Hold it landscape (sideways).",
    "Draw a rectangle at the top centre. Write inside it: 'Fever above 38°C?'",
    "Draw a line going left from the rectangle. Label it 'YES'. Draw a line going right. Label it 'NO'.",
    "At the end of the YES line, draw a new rectangle. Write: 'Is the student vomiting?'",
    "From this rectangle, draw YES (left) and NO (right) branches.",
    "End the YES branch with an oval leaf node: 'Refer to hospital immediately.'",
    "End the NO branch with an oval leaf node: 'Send student home and inform parents.'",
    "Go back to the root. At the end of the NO branch, draw a rectangle: 'Has the student eaten today?'",
    "End its YES branch with an oval: 'Give paracetamol. Rest in sick room 30 minutes.'",
    "End its NO branch with an oval: 'Give food and water. Monitor for 20 minutes. Return to class if improved.'",
    "Count your leaf nodes. Write the total at the bottom of the page.",
    "Test your tree: student has fever 39°C and is vomiting. Trace the path and write the recommendation.",
    "Test again: student has no fever and has not eaten. Trace and write the recommendation.",
  ],
  "Notice how every decision follows a clear, traceable path. This is what makes decision trees explainable AI. A health worker using this tree can show the student's parents exactly which questions led to each decision."
));
C.push(spacer());

// 1.9.2
C.push(h3("1.9.2  Advantages and Limitations of Decision Trees"));
C.push(para("Decision trees have several strong advantages that make them valuable in practice. They are easy to understand — anyone can follow the branches of a tree without any technical knowledge. They are fast to use once trained — following a path from root to leaf takes almost no computing power. They work with both numerical data (temperature) and categorical data (yes/no, type of medicine). They handle missing data reasonably well. And they are naturally interpretable — the tree itself is the explanation, requiring no additional tools."));
C.push(para("But decision trees also have real limitations. The most important limitation is overfitting. A very detailed decision tree can learn the training data too precisely — creating a complex, branching structure that handles the training examples perfectly but fails to generalise to new data. Imagine a tree that has a separate leaf node for almost every patient in the training dataset. It would give the right answer for all 200 training cases but fail badly on the 201st case it has never seen."));
C.push(para("Decision trees can also be unstable. Small changes in the training data — removing one or two examples, or adding a few more — can sometimes produce a completely different tree structure. This instability makes it hard to trust a decision tree trained on a small or noisy dataset. In Nepal, where labelled training data for many applications is still limited, this instability can be a practical problem."));
C.push(para("The solution to many decision tree limitations is the Random Forest. A Random Forest builds hundreds or thousands of decision trees, each trained on a slightly different random sample of the training data and a random subset of the features. When making a prediction, all the trees vote — and the majority vote wins. This ensemble approach is much more accurate and more stable than any single tree. The trade-off is that a Random Forest is much harder to interpret — you cannot easily read 1,000 trees the way you can read one."));

C.push(wordAlert([
  ["Random Forest","An ensemble AI method that builds many decision trees and takes a majority vote among them for more accurate, stable predictions."],
  ["Ensemble method","An AI approach that combines many models — like a Random Forest — to produce better results than any single model."],
  ["Overfitting","When a decision tree learns its training data too precisely and fails to generalise to new examples it has not seen before."],
  ["Pruning","The process of simplifying a decision tree by removing branches that do not significantly improve accuracy — reducing overfitting."],
]));

C.push(cmpTable(
  ["Feature","Single Decision Tree","Random Forest"],
  [
    ["Number of trees","One","Hundreds or thousands"],
    ["Explainability","High — can trace every decision","Low — 1,000 trees cannot be read easily"],
    ["Accuracy","Moderate","High"],
    ["Overfitting risk","High without pruning","Low — averaging reduces overfitting"],
    ["Speed to train","Fast","Slower — must train many trees"],
    ["Speed to use","Very fast","Moderate — must aggregate many trees"],
    ["Nepal use case","School health triage prototype","eSewa fraud detection system"],
  ]
));
C.push(spacer());

C.push(practical(
  "Evaluate a Decision Tree for Fairness",
  [
    "Read the following scenario carefully: A university in Kathmandu uses a decision tree AI to select students for a computer science scholarship. The tree has three questions: (1) Is the student's SEE grade in Mathematics Grade A or above? (2) Is the student from a Kathmandu Valley school? (3) Is the student's family income below 40,000 rupees per month?",
    "On your paper, draw this three-question decision tree. The leaf node for YES, YES, YES is 'Eligible.' All other paths lead to 'Not eligible.'",
    "Now think about this tree critically. A student from Sindhupalchok scored Grade A+ in Mathematics, has a family income of 25,000 rupees, but studied at a district school — not a Kathmandu Valley school. Trace the path and write the outcome.",
    "Write one sentence explaining which of the five principles of responsible AI this tree most clearly violates.",
    "Rewrite the second question to make the tree fairer. What question would better capture what the scholarship is trying to achieve — supporting talented students from disadvantaged backgrounds?",
    "Compare your revised question with a partner. Which version produces more equitable outcomes?",
  ],
  "Notice how the choice of questions in a decision tree directly determines who benefits and who is excluded. This is why fairness auditing of AI decision trees is essential before they are used in any public service in Nepal."
));

C.push(qq(
  "What is the main advantage of a Random Forest over a single decision tree?",
  "It is easier to understand and explain to non-technical users",
  "It requires no training data to build",
  "It is more accurate and stable because it combines many trees into a majority vote",
  "It can make decisions 1,000 times faster than a single tree"
));
C.push(spacer());

C.push(reflect("The Nagarik App wants to add an AI feature using a decision tree to help citizens quickly find the right government office for their specific need — passport office, citizenship office, land registration office, tax office, or social welfare office. You are asked to help design the decision tree. What should the root node question be? Draw the first two levels of the tree. Think about the millions of different Nepali citizens who will use this app — including elderly people, non-Nepali-speaking citizens, people with disabilities, and people from rural areas. What questions might be difficult for some users to answer? How would you make the tree accessible to all?"));

C.push(topTech("Decision Trees in AutoML Platforms","Modern AutoML platforms like Google Cloud AutoML and H2O.ai automatically build, test, and compare hundreds of decision trees and other ML models on your data — selecting the best one without requiring you to write any code. Nepali businesses and government agencies are beginning to use these tools for tasks like customer segmentation, fraud detection, and service demand forecasting. This connects to decision trees because AutoML makes this powerful technique accessible to organisations without dedicated data science teams."));

C.push(career(
  "Decision trees and Random Forests are among the most widely used tools in applied Machine Learning. Professionals who can build, interpret, and evaluate them are highly employable across Nepal's banking, healthcare, and government sectors.",
  "Data Analyst at Nepal Rastra Bank",
  "A data analyst at Nepal Rastra Bank uses decision tree and Random Forest models to identify banks and financial institutions that may be taking on excessive risk. They prepare data from hundreds of bank submissions, train and test models, create fairness reports comparing outcomes across different bank types and sizes, and present findings to senior economists and regulators."
));

C.push(keyPoints([
  "A decision tree makes decisions by asking a series of yes-or-no questions — starting at the root node and ending at leaf nodes.",
  "Decision trees are trained on labelled data using supervised learning.",
  "Decision trees are explainable AI — every decision path can be traced and understood.",
  "Overfitting is the main weakness of decision trees — solved by pruning or by using a Random Forest.",
  "A Random Forest builds many decision trees and takes a majority vote — much more accurate but less explainable.",
  "The choice of questions in a decision tree directly affects fairness — poorly chosen features can cause discrimination.",
  "Decision trees are used in Nepal for healthcare triage, fraud detection, credit scoring, and government service routing.",
]));
C.push(spacer());
C.push(new Paragraph({children:[new TextRun({text:"",font:"Arial"})],pageBreakBefore:true}));

// ═══════════════════════════════════════════════════════════════════════════
// SECTION 1.10
// ═══════════════════════════════════════════════════════════════════════════
C.push(h2("1.10  The Future of AI in Nepal"));
C.push(qr("1.10 — The Future of AI in Nepal (Theory), (Basic)"));

C.push(para("You are part of the generation that will shape how AI develops in Nepal. The technology that exists today — Narrow AI, Machine Learning, Deep Learning, Generative AI — is already transforming Nepali life. But the changes of the past decade are modest compared to what the next decade will likely bring. In this final section, we look forward — at the opportunities, the challenges, and the choices that Nepal must make as AI continues to develop."));

// 1.10.1
C.push(h3("1.10.1  AI and Nepal's Digital Economy"));
C.push(para("Nepal's economy is growing and diversifying. The IT sector is one of the fastest-growing sectors, with companies like Leapfrog Technology, Cotiviti Nepal, and CloudFactory exporting software services globally. The fintech sector — eSewa, Khalti, digital banking — is transforming how Nepalis manage money. Agriculture, tourism, and manufacturing are beginning to adopt digital tools. AI will be a central part of all of these transformations."));
C.push(para("Nepal's young, rapidly growing population is both an opportunity and a challenge for AI adoption. Nepal has a significant youth demographic — a large proportion of the population is under 30. This generation is digitally native, adaptable, and hungry for economic opportunity. If they receive quality education in AI, data science, and related fields, Nepal could become a significant exporter of AI talent and AI-powered services — as India did with software services in the 1990s and 2000s."));
C.push(para("The challenge is investment in education and infrastructure. Building the AI skills that the economy needs requires universities to update their curricula, teachers to be retrained, school computer labs to have reliable internet, and students to have access to devices. Nepal's government has committed to the Digital Nepal Framework and has invested in expanding broadband connectivity. Whether these investments keep pace with the speed of AI development globally will determine whether Nepal can participate meaningfully in the AI economy — or be left on the margins."));

// 1.10.2
C.push(h3("1.10.2  AI and Nepal's Social Challenges"));
C.push(para("Nepal faces significant social challenges: poverty, gender inequality, caste discrimination, geographical isolation, and high rates of youth migration abroad for work. AI could contribute to addressing some of these challenges — or it could make them worse, if not designed with equity explicitly in mind."));
C.push(para("AI tools designed specifically for Nepal's context — in Nepali language, tested on Nepali data, adapted to Nepal's geography and infrastructure — could extend services to communities that have historically been underserved. Health AI that works on low-end smartphones without continuous internet. Education AI that works offline and switches between Nepali, Maithili, Newari, and other languages. Agricultural AI that provides advice relevant to Nepal's diverse agro-ecological zones. These are achievable goals — but they require investment, local research, and policy support."));
C.push(para("The risk is that AI developed globally — primarily by large American and Chinese companies using primarily English and Chinese data — arrives in Nepal without adaptation. AI that does not understand Nepali language, Nepali culture, or Nepali conditions will not serve Nepali citizens well. It may actively harm them — by misunderstanding their language, by applying inappropriate standards, or by reflecting values that do not align with Nepali society. Nepal needs its own AI researchers, its own datasets, and its own governance frameworks to ensure AI serves Nepal's specific needs."));

// 1.10.3
C.push(h3("1.10.3  What You Can Do: AI Citizenship for the AI Age"));
C.push(para("You do not need to be an engineer to be an intelligent, engaged, and responsible participant in the AI age. You need to be an informed citizen — someone who understands what AI is, what it can and cannot do, and what values should guide its use. Here are the specific things that every Grade 6 student in Nepal should aim to develop as they grow up in the AI age."));
C.push(para("First, develop AI literacy. Understand the basic ideas of this chapter — what AI is, how it learns, what its types are, and what its risks are. This foundation will help you evaluate AI claims in the media, understand AI tools you encounter in daily life, and make informed decisions about when to trust AI and when to question it."));
C.push(para("Second, practice critical thinking about AI outputs. Whenever you use an AI tool — a chatbot, a search engine, a recommendation system — ask: Where did this AI learn? What data was it trained on? Who built it and what were their goals? What might this AI get wrong? Does it have biases I should be aware of? These questions do not make you anti-technology. They make you a thoughtful and responsible technology user."));
C.push(para("Third, stay curious about the future. AI is developing faster than almost any technology in history. The tools that will be available when you finish school are unimaginable from where we stand today. The specific tools matter less than the underlying ability to keep learning — to pick up new AI tools, understand their principles, and apply them to new problems. The most valuable skill in the AI age is not knowledge of any particular tool. It is the capacity to keep learning."));
C.push(para("Fourth, think about values. AI is not neutral. Every AI system reflects choices made by the people who built it — choices about what data to use, what outcomes to optimise, what groups of people to test it on. When you use AI tools, think about whose values they reflect. When you notice that an AI system seems unfair, speak up. When you study AI ethics — as you have in this chapter — you are developing the capacity to be an advocate for responsible and equitable AI in Nepal."));

C.push(reflect("Think about the Nepal you will be living in when you are 25 years old. AI will be much more powerful by then. Some jobs that exist today will be automated. New jobs that do not exist today will have been created. Think about your own interests, talents, and the community you want to serve. What kind of work do you imagine doing? How do you think AI might affect that work — making it easier, making it obsolete, or opening new possibilities? What steps will you take in the next five years to make sure you are prepared for the AI-shaped future?"));

C.push(topTech("AI for Social Good — Nepal Examples","Organisations around the world — including in Nepal — are using AI specifically to address social and humanitarian challenges. UNICEF's Magic Box project uses AI and satellite data to support disaster response in Nepal. The World Food Programme uses AI to target food assistance to the most vulnerable Nepali communities. Nepali NGOs are beginning to use AI tools to map health needs in underserved districts. This connects to the future of AI in Nepal because it shows that AI's most important applications may be in addressing social challenges — if it is designed with social equity as the primary goal."));

C.push(career(
  "Nepal's AI future depends on young people who can both build AI systems and ensure they are used responsibly. This requires a combination of technical skill, critical thinking, and social awareness.",
  "AI Entrepreneur — Founder of a Nepali AgriTech Startup",
  "A young entrepreneur in Kathmandu builds AI tools for Nepali farmers. They identify the most pressing agricultural challenges through fieldwork in rural districts, develop mobile AI apps that work in low-connectivity environments, partner with agricultural universities to collect and label training data, test tools with real farming communities, and work with the Ministry of Agriculture to scale successful tools across the country."
));

C.push(keyPoints([
  "Nepal's growing IT sector and young digital-native population make it well-positioned to benefit from AI.",
  "AI tools designed for Nepal's specific languages, geography, and conditions are essential for equity.",
  "Global AI tools developed without Nepali context may not serve Nepali citizens well — and may actively harm them.",
  "AI citizenship in the AI age requires literacy, critical thinking, curiosity, and a commitment to values.",
  "Nepal needs its own AI researchers, datasets, and governance frameworks to shape AI for Nepali society.",
  "The most valuable skill in the AI age is not knowledge of any particular tool — it is the ability to keep learning.",
  "You are part of the generation that will decide how AI develops in Nepal — this chapter is your starting point.",
]));
C.push(spacer());
C.push(new Paragraph({children:[new TextRun({text:"",font:"Arial"})],pageBreakBefore:true}));

// ═══════════════════════════════════════════════════════════════════════════
// EXERCISES
// ═══════════════════════════════════════════════════════════════════════════
C.push(h1("Exercises"));
C.push(spacer());

// MCQ
C.push(h2("Part A: Multiple Choice Questions"));
C.push(para("Circle the letter of the best answer for each question."));
C.push(spacer());

const mcqs=[
  {q:"Which of the following best describes Artificial Intelligence?",a:"A robot that looks and moves exactly like a human",b:"Computer software that can only follow exact programmed instructions",c:"Computer systems that perform tasks requiring human-like thinking and learning",d:"A computer that runs faster than all other computers"},
  {q:"Alan Turing's most famous contribution to AI was:",a:"Building the world's first neural network in 1960",b:"Asking whether machines could think and designing the Turing Test",c:"Inventing the internet in 1969",d:"Creating the first self-driving car in 1985"},
  {q:"Which type of AI currently exists in the real world?",a:"Super AI",b:"Artificial Superintelligence",c:"General AI",d:"Narrow AI"},
  {q:"Machine Learning differs from traditional programming because:",a:"Machine Learning programs are written entirely in Nepali language",b:"Machine Learning computers are faster than programming computers",c:"Machine Learning finds its own rules from data instead of following rules written by programmers",d:"Machine Learning does not need any data to work"},
  {q:"In supervised learning, what is the role of a 'label'?",a:"It names each layer of the neural network",b:"It is the correct answer attached to each training example",c:"It is the number of features used for training",d:"It is the error rate of the model"},
  {q:"Which type of Machine Learning best describes AlphaGo learning to play the board game Go by playing millions of games against itself?",a:"Supervised learning",b:"Unsupervised learning",c:"Clustering",d:"Reinforcement learning"},
  {q:"In a neural network, the hidden layers are responsible for:",a:"Storing the training data permanently",b:"Receiving the initial raw input data",c:"Finding increasingly complex patterns as data flows through",d:"Producing the final prediction or classification"},
  {q:"Backpropagation in a neural network is used to:",a:"Add more nodes to the network when needed",b:"Adjust weights to reduce prediction errors — working backwards through the layers",c:"Store labelled training data inside the network",d:"Remove layers that are not contributing to the output"},
  {q:"Which AI technique reads handwritten Nepali addresses on parcels and converts them to digital text?",a:"Reinforcement learning",b:"Optical Character Recognition (OCR)",c:"Sentiment analysis",d:"Generative AI"},
  {q:"When a language AI generates confidently written but factually incorrect information, this is called:",a:"Overfitting",b:"Bias",c:"Hallucination",d:"Adversarial attack"},
  {q:"eSewa's fraud detection AI monitors transactions. This is best described as:",a:"Unsupervised learning — because it finds unknown patterns",b:"Supervised learning — because it was trained on labelled examples of genuine and fraudulent transactions",c:"Reinforcement learning — because it receives rewards for correct decisions",d:"Generative AI — because it generates a new response for each transaction"},
  {q:"Which of the five principles of responsible AI is violated when an AI scholarship system rejects qualified students but cannot explain why?",a:"Safety",b:"Transparency",c:"Privacy",d:"Accountability"},
  {q:"A Random Forest improves on a single decision tree mainly because:",a:"It is much easier to explain to non-technical users",b:"It requires no training data",c:"It combines many trees into a majority vote, reducing overfitting and improving accuracy",d:"It can only make decisions about one type of problem"},
  {q:"Which AI application would most directly help a flood-prone community in Terai, Nepal?",a:"An AI that recommends movies based on viewing history",b:"An AI that detects early signs of stroke in brain scans",c:"A flood early warning AI that monitors rainfall and river levels and sends SMS alerts",d:"An AI that translates English websites into Nepali"},
];
mcqs.forEach((m,i)=>{
  C.push(new Paragraph({spacing:{before:120,after:40},children:[new TextRun({text:`${i+1}. ${m.q}`,font:"Arial",size:22,bold:true})]}));
  ["a","b","c","d"].forEach(opt=>C.push(new Paragraph({spacing:{before:20,after:20},indent:{left:360},children:[new TextRun({text:`${opt})  ${m[opt]}`,font:"Arial",size:22})]})));
  C.push(spacer());
});

// SHORT ANSWER
C.push(h2("Part B: Short Answer Questions"));
C.push(para("Write 2–5 sentences for each answer. Use examples from Nepal where possible."));
C.push(spacer());
const shortQs=[
  "Define Artificial Intelligence and explain what makes it different from ordinary computer software.",
  "Differentiate between Narrow AI and General AI. Give one real Nepali example of Narrow AI.",
  "Explain the difference between supervised and unsupervised learning using one Nepali example of each.",
  "What is a neural network? Describe the purpose of each of the three main layers.",
  "What is Deep Learning, and why did it become so important after 2012?",
  "Explain what Natural Language Processing (NLP) is and why it is particularly challenging to build for the Nepali language.",
  "What is the 'hallucination' problem in generative AI? Why is it dangerous for students using AI tools?",
  "What is the 'black box' problem in AI? Why does it matter for citizens in Nepal when AI makes decisions about their lives?",
  "Explain two ways AI is currently used in Nepal's healthcare system to extend specialist services to remote areas.",
  "What is AI bias? Describe a specific scenario in Nepal where AI bias could cause unfair outcomes.",
  "Define the principle of accountability in responsible AI. Give a specific Nepali example of what happens when accountability is unclear.",
  "What is a decision tree? Describe the root node, branch node, and leaf node using a health triage example.",
  "Why is a Random Forest more accurate than a single decision tree? What does the AI sacrifice by using many trees?",
  "Describe two specific actions a Grade 6 student in Nepal should take to use AI tools responsibly.",
];
shortQs.forEach((q,i)=>C.push(new Paragraph({
  spacing:{before:80,after:80},
  numbering:{reference:"numbers",level:0},
  children:[new TextRun({text:q,font:"Arial",size:22})]
})));
C.push(spacer());

// LONG ANSWER
C.push(h2("Part C: Long Answer Questions"));
C.push(para("Write a full, well-organised answer for each question. Use examples from Nepal in every answer."));
C.push(spacer());
const longQs=[
  "Describe Artificial Intelligence in detail. Explain what it is, how it differs from traditional computer software, and how human and machine intelligence compare across at least six dimensions. Then describe all three types of AI — Narrow, General, and Super — giving at least one Nepali example for Narrow AI and explaining why General AI does not yet exist.",
  "Explain Machine Learning in detail. Describe how it differs from traditional programming, explain all three types of Machine Learning (supervised, unsupervised, and reinforcement), give a real Nepali example for each type, and describe the problem of overfitting and how it is prevented.",
  "Describe how a neural network is structured and trained. Use the terms node, layer, weight, loss function, backpropagation, and gradient descent accurately. Explain Deep Learning and describe three real applications of Deep Learning currently in use in Nepal.",
  "Compare and contrast the benefits and risks of AI in Nepal's society. Discuss at least four benefits and four risks with specific Nepali examples. For each risk you describe, suggest one specific step that Nepal's government, businesses, or citizens could take to reduce it.",
  "Explain the five principles of responsible AI — fairness, transparency, accountability, privacy, and safety — in detail. For each principle, describe: (a) what it means, (b) what a violation looks like in a Nepali context, and (c) a specific example of good practice from Nepal or a country with similar challenges.",
  "Describe the structure and function of a decision tree in Machine Learning. Explain how it is trained, how it is used to make predictions, its advantages compared to other ML models, its limitations, and how a Random Forest addresses those limitations. Design and describe a complete decision tree that could be used by the Nagarik App to direct citizens to the correct government office for their specific service need — showing at least six questions and seven leaf nodes.",
  "Write a detailed analysis of how AI is changing — and could further change — education in Nepal. Discuss three specific AI applications in education, evaluate their benefits for Nepali students, identify two significant risks or equity concerns, and recommend what Nepal's Ministry of Education should do to ensure AI in education serves all students fairly — including those in remote districts without reliable internet.",
];
longQs.forEach((q,i)=>C.push(new Paragraph({
  spacing:{before:80,after:80},
  numbering:{reference:"numbers",level:0},
  children:[new TextRun({text:q,font:"Arial",size:22})]
})));
C.push(spacer());

// PRACTICAL
C.push(h2("Part D: Practical Questions"));
C.push(para("Complete each task on a computer or on paper as directed. Each task should produce a specific output that you submit to your teacher."));
C.push(spacer());
const practicalQs=[
  "On paper or using drawing software, draw a labelled diagram of a five-layer deep neural network processing a photo of a sel roti dish. Label: input layer (showing pixel values entering), hidden layers 1 through 3 (labelling what each layer detects — edges, shapes, complete object), and output layer (showing classification probabilities for three Nepali foods). Include at least four nodes in each layer and show arrows indicating data flow direction.",
  "Open an AI chatbot approved by your teacher (such as ChatGPT, Gemini, or a school-approved alternative). Ask it: 'Give me five facts about Nepal's 2015 earthquake.' Record the AI's five facts. Then verify each fact using a reliable news source — The Kathmandu Post, BBC Nepal, or a government report. For each fact, note whether it is: (a) Correct, (b) Approximately correct, (c) Wrong, or (d) Unverifiable. Write a paragraph summarising what this exercise tells you about the hallucination risk in language AI.",
  "Design a complete decision tree for the following scenario: An AI app for the Nagarik App must help Nepali citizens find the right government service office. The tree should handle at least five different services (passport renewal, citizenship certificate, driving licence, land ownership certificate, tax registration). Draw the full tree with clearly labelled root node, at least four branch nodes, and five or more leaf nodes. Then test your tree with three different citizen scenarios and write the recommendation the tree produces for each.",
  "Create a Microsoft Word or Google Docs document titled 'AI in My Nepal — A Personal Guide.' The document must include: (a) A title page with your name and class, (b) A table comparing three AI applications you use or are affected by in Nepal — columns: Application Name, Type of AI, How it helps, One risk, (c) A section of 200 words describing one AI application you think Nepal needs but does not have yet — including what type of AI it would use and what training data it would need, (d) A reflection of 100 words on how you will use AI responsibly in your own studies. Format the document with proper headings, consistent font, and coloured table headers.",
  "Working individually, write a 300–400 word essay arguing for or against the following statement: 'Nepal's government should ban the use of AI in any decision that directly affects a citizen's rights — such as scholarship selection, loan approval, or visa applications.' Your essay must: use the terms 'transparency', 'accountability', and 'fairness' correctly, include at least one specific Nepali example to support your argument, and acknowledge the strongest counterargument before rebutting it.",
];
practicalQs.forEach(q=>C.push(new Paragraph({
  spacing:{before:80,after:80},
  numbering:{reference:"bullets",level:0},
  children:[new TextRun({text:q,font:"Arial",size:22})]
})));
C.push(spacer());

// PROJECT WORK
C.push(h2("Part E: Project Work"));
C.push(spacer());
C.push(projectBox(
  "Nepal AI Solution Designer: Building AI for Real Nepali Problems",
  "In this project, you will research a real challenge facing a Nepali community, design a complete AI solution for it, and present your solution to the class — demonstrating all the key skills and knowledge from Chapter 1.",
  "Research, Design, and Document Your AI Solution (Individual)",
  "Step 1 — Choose your problem. Select ONE from the following real challenges in Nepal: (a) Mountain farmers in Humla cannot reliably predict whether the harvest season weather will be good enough to bring crops to market before winter. (b) Community health workers in Karnali Province need guidance on whether a sick child needs urgent referral to a district hospital. (c) Students in remote districts with no reliable internet need personalised study support for SEE preparation. (d) Shopkeepers in Thamel market need to predict which tourist souvenir products will sell best in each tourism season. Step 2 — Research your problem. Write 150–200 words describing the problem in detail — who is affected, how serious the problem is, and what solutions currently exist. Step 3 — Design your AI solution. Create a design document with ALL of the following sections: (i) The name and type of your AI (Narrow AI only — explain why). (ii) The specific Machine Learning approach (supervised, unsupervised, or reinforcement — justify your choice). (iii) The training data your AI needs — describe at least six specific types of data, where each would come from, and any challenges in collecting it in Nepal. (iv) A complete decision tree with at least five questions and six leaf nodes that your AI uses to make its recommendation — draw this clearly with all nodes and branches labelled. (v) A description of how the AI would be delivered to users — mobile app, SMS, voice, tablet — and why this delivery method is appropriate for your target community in Nepal. (vi) Three specific benefits the AI brings to the target community. (vii) Two significant risks — one technical risk (e.g. bias, hallucination) and one social risk (e.g. job displacement, privacy) — and how you would address each one using the principles of responsible AI. (viii) A fairness evaluation: identify two groups of users who might be disadvantaged by your AI, and describe how you would test for and address this. Your complete design document should be at least three pages — typed or neatly handwritten, with all diagrams clearly drawn. Submit as a document file or physical paper to your teacher.",
  "Present to the Class and Peer Review (Groups of 3)",
  "In groups of three, combine your three individual designs and choose the strongest one to present to the class. Each group member is responsible for a different part of the 7-minute presentation: Member 1 presents the problem and AI solution overview (2 minutes). Member 2 presents the decision tree and training data (2 minutes). Member 3 presents the benefits, risks, fairness evaluation, and ethical principles (3 minutes). After the presentation, your group answers at least three questions from classmates or the teacher. Then, your group reviews a different group's AI design using the Peer Review Checklist below. Complete the checklist honestly and give it to the group you reviewed. Peer Review Checklist — rate each item 1 (weak) to 5 (excellent): (1) Is the problem clearly defined and significant for Nepal? (2) Is the type of AI correctly identified and justified? (3) Is the choice of Machine Learning approach appropriate and well-explained? (4) Is the training data description specific and realistic for Nepal? (5) Is the decision tree correctly structured and logical? (6) Are the benefits relevant and achievable? (7) Are the risks identified accurately and addressed seriously? (8) Is the fairness evaluation thorough and honest? (9) Is the presentation clear, confident, and accessible to the audience? Submission checklist: Individual design document (minimum 3 pages), Completed peer review checklist with the names of both groups, A one-sentence contribution statement from each group member: 'My role in this project was ____.' All documents submitted to teacher by the agreed deadline in the format specified (digital or physical)."
));
C.push(spacer());

// ── BUILD DOCUMENT ───────────────────────────────────────────────────────
const doc=new Document({
  numbering:{config:[
    {reference:"bullets",levels:[{level:0,format:LevelFormat.BULLET,text:"•",alignment:AlignmentType.LEFT,style:{paragraph:{indent:{left:720,hanging:360}}}}]},
    {reference:"numbers",levels:[{level:0,format:LevelFormat.DECIMAL,text:"%1.",alignment:AlignmentType.LEFT,style:{paragraph:{indent:{left:720,hanging:360}}}}]},
  ]},
  styles:{
    default:{document:{run:{font:"Arial",size:22}}},
    paragraphStyles:[
      {id:"Heading1",name:"Heading 1",basedOn:"Normal",next:"Normal",quickFormat:true,run:{size:36,bold:true,font:"Arial"},paragraph:{spacing:{before:400,after:180},outlineLevel:0}},
      {id:"Heading2",name:"Heading 2",basedOn:"Normal",next:"Normal",quickFormat:true,run:{size:30,bold:true,font:"Arial"},paragraph:{spacing:{before:320,after:140},outlineLevel:1}},
      {id:"Heading3",name:"Heading 3",basedOn:"Normal",next:"Normal",quickFormat:true,run:{size:26,bold:true,font:"Arial"},paragraph:{spacing:{before:240,after:100},outlineLevel:2}},
      {id:"Heading4",name:"Heading 4",basedOn:"Normal",next:"Normal",quickFormat:true,run:{size:24,bold:true,font:"Arial"},paragraph:{spacing:{before:180,after:80},outlineLevel:3}},
    ]
  },
  sections:[{
    properties:{page:{size:{width:12240,height:15840},margin:{top:1080,right:1080,bottom:1080,left:1080}}},
    children:C
  }]
});

Packer.toBuffer(doc).then(buf=>{
  fs.writeFileSync("/mnt/user-data/outputs/Chapter1_WhatIsAI_Grade6_120pages.docx",buf);
  console.log("Done! File size: " + Math.round(buf.length/1024) + " KB");
}).catch(e=>console.error(e));
