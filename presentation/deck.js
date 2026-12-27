const pptxgen = require("pptxgenjs");
const { applyTheme } = require("/mnt/skills/public/pptx/scripts/apply_theme.js");
const THEME = { name: "Qayz", headFontFace: "Readex Pro", bodyFontFace: "Readex Pro",
  colors: { dk1:"1F1A17", lt1:"FFFFFF", dk2:"2F6F8A", lt2:"F3EEE8", accent1:"D9480F", accent2:"2F6F8A", accent3:"E9C46A", accent4:"2B7A4B", accent5:"8F1D0B", accent6:"4A423C", hlink:"2F6F8A", folHlink:"4A423C" } };
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
pres.rtlMode = true;
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = "قيظ"; pres.author = "Deema Majid AlMaarik";
const C = pres.SchemeColor;
const W = 13.33, H = 7.5, M = 0.6;
const R = { rtlMode: true, align: "right", isTextBox: true };

pres.defineSlideMaster({ title: "DARK", background: { color: "1F1A17" },
  objects: [{ placeholder: { options: { name: "title", type: "title", x: M, y: 2.2, w: W-2*M, h: 1.6, fontSize: 72, bold: true, color: C.accent1, align: "right", rtlMode: true }, text: "" } },
            { placeholder: { options: { name: "body", type: "body", x: M, y: 3.9, w: W-2*M, h: 1.2, fontSize: 23, color: C.background1, align: "right", rtlMode: true }, text: "" } }] });
pres.defineSlideMaster({ title: "CONTENT", background: { color: "FFFFFF" },
  objects: [{ placeholder: { options: { name: "title", type: "title", x: M, y: 0.45, w: W-2*M, h: 0.9, fontSize: 32, bold: true, color: C.text1, align: "right", rtlMode: true, valign: "middle" }, text: "" } }],
  slideNumber: { x: 0.4, y: 6.95, w: 0.6, h: 0.35, fontSize: 11, color: "4A423C" } });

function circle(s, x, y, d, txt, fill) {
  s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { color: fill } });
  s.addText(txt, { x, y, w: d, h: d, fontSize: d*28, bold: true, color: "FFFFFF", align: "center", valign: "middle", isTextBox: true, margin: 0 });
}


function heat(w){const st=[[18,"2F6F8A"],[24,"E9C46A"],[28,"F08C3A"],[31,"D9480F"],[35,"8F1D0B"]];
 const mix=(a,b,t)=>[0,2,4].map(i=>Math.round(parseInt(a.substr(i,2),16)+(parseInt(b.substr(i,2),16)-parseInt(a.substr(i,2),16))*t).toString(16).padStart(2,"0")).join("").toUpperCase();
 if(w<=st[0][0])return st[0][1];for(let i=1;i<st.length;i++)if(w<=st[i][0])return mix(st[i-1][1],st[i][1],(w-st[i-1][0])/(st[i][0]-st[i-1][0]));return st[4][1];}
function bullets(s,items,x,y,w,size){s.addText(items.map((t,i)=>({text:t,options:{bullet:true,breakLine:i<items.length-1,paraSpaceAfter:8}})),{...R,x,y,w,h:items.length*0.62,fontSize:size||17,color:"1F1A17",valign:"top"});}

// 1 title
let s = pres.addSlide({ masterName: "DARK" });
const CT = { rtlMode: true, align: "center", isTextBox: true, margin: 0 };
s.addImage({path:"../logo/qayz-mark-light-crop.png",x:(W-3.0)/2,y:0.95,w:3.0,h:3.0*255/432,altText:"شعار قَيْظ: خوذة سلامة فيها ترمومتر"});
s.addText("قَيْظ", { ...CT, x: M-0.01, y: 3.05, w: W-2*M, h: 1.75, fontSize: 96, bold: true, color: "D9480F" });
s.addText("متى يتخلى العامل عن معدات السلامة بسبب الحر؟", { ...CT, x: M, y: 5.0, w: W-2*M, h: 0.75, fontSize: 29, color: "FFFFFF" });
s.addText("المخالف الحقيقي هو الحر، مو العامل.", { ...CT, x: M, y: 5.75, w: W-2*M, h: 0.75, fontSize: 29, bold: true, color: "F08C3A" });
s.addText("هاكاثون صناعيو المستقبل · مسار المكتشف · ديما ماجد المعارك", { ...CT, x: M, y: 6.8, w: W-2*M, h: 0.45, fontSize: 16, color: "B8ADA3" });
s.addNotes("قَيْظ يعني أشد حر الصيف. المشروع يدرس متى يشيل العامل معدات السلامة بسبب الحر داخل المصنع.");


// 1b summary
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("الفكرة باختصار", { placeholder: "title" });
s.addShape(pres.shapes.ROUNDED_RECTANGLE,{x:M,y:1.6,w:W-2*M,h:3.2,fill:{color:"F3EEE8"},line:{color:"F3EEE8"},rectRadius:0.12});
s.addText("العامل في المصنع الحار يشيل الخوذة والكمامة لأنها تزيد حرارته، فيصير عرضة للإصابة، والمصنع يعاقبه بدون ما يعرف السبب. «قَيْظ» يربط كاميرا تكشف لبس معدات السلامة بحساسات حرارة في كل منطقة، فيحدد أي منطقة وأي ساعة يبدأ فيها العمال يشيلون معداتهم، وعند أي درجة. بعدها يوصي المصنع بتبريد المكان الصح: شفط الهواء الحار، أو مظلة، أو وقت راحة. النظام يعدّ فقط ولا يحفظ وجوهًا. ونقيس الأثر بنسبة لبس المعدات قبل التبريد وبعده.",{...R,x:M+0.4,y:1.8,w:W-2*M-0.8,h:2.8,fontSize:18,color:C.text1,valign:"middle",lineSpacingMultiple:1.2});
const facts=[["المسار","المكتشف"],["المجال","الأمن والسلامة وصحة العمال"],["المكان","مصانع الرياض"]];
facts.forEach(([a,b],i)=>{const cw=(W-2*M-0.6)/3,x=W-M-cw-i*(cw+0.3);
  s.addText(a,{...R,x,y:5.15,w:cw,h:0.4,fontSize:14,color:"4A423C"});
  s.addText(b,{...R,x,y:5.55,w:cw,h:0.6,fontSize:18,bold:true,color:C.accent1});});

// 2 problem
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("في الحر، معدات السلامة نفسها تصير عبئًا على العامل", { placeholder: "title" });
const prob = [["1","الخوذة والكمامة تسخّن الجسم","في مصنع حار، المعدات تزيد الحرارة والتعرّق."],
              ["2","فالعامل يشيلها أو يرخيها","يحاول يرتاح، فيصير مكشوفًا للإصابة."],
              ["3","والمصنع يعاقب بدون ما يعرف السبب","المخالفة تنسجل، والمكان الحار يبقى حار."]];
prob.forEach(([n,t,d],i)=>{const y=1.75+i*1.55;
  circle(s, W-M-0.9, y, 0.9, n, ["C27C0E","D9480F","8F1D0B"][i]);
  s.addText(t,{...R,x:M,y:y-0.05,w:W-2*M-1.2,h:0.55,fontSize:22,bold:true,color:C.text1});
  s.addText(d,{...R,x:M,y:y+0.5,w:W-2*M-1.2,h:0.45,fontSize:17,color:"4A423C"});});
s.addNotes("المشكلة سلسلة: حرارة، ثم خلع المعدات، ثم إصابة أو عقوبة. الحل الحالي يعالج آخر حلقة بس.");


// 2b evidence
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("الحر في المصانع السعودية حقيقي", { placeholder: "title" });
[["32.5°","متوسط الإجهاد الحراري المقاس لعمال مصنع حديد في الجبيل، وهو فوق الحد المسموح","D9480F"],["24٪","من العمال كانوا في منطقة الخطر من الإجهاد الحراري","8F1D0B"]].forEach(([v,t,c],i)=>{const cw=(W-2*M-0.4)/2,x=W-M-cw-i*(cw+0.4);
  s.addShape(pres.shapes.ROUNDED_RECTANGLE,{x,y:1.7,w:cw,h:3.3,fill:{color:"F3EEE8"},line:{color:"F3EEE8"},rectRadius:0.12});
  s.addText(v,{x,y:1.95,w:cw,h:1.5,fontSize:80,bold:true,color:c,align:"center",isTextBox:true});
  s.addText(t,{...R,align:"center",x:x+0.4,y:3.6,w:cw-0.8,h:1.1,fontSize:16,color:C.text1});});
s.addText("المكاتب وغرف التحكم غالبًا مكيفة، بس صالات الإنتاج الثقيلة والمستودعات حارة، وهي اللي يستهدفها قَيْظ.",{...R,x:M,y:5.3,w:W-2*M,h:0.6,fontSize:17,bold:true,color:C.text1});
s.addText("المصدر: Heat Stress among Steel Workers in Al Jubail, Saudi Arabia، مجلة JEOH، 2020. ملخص الدراسة ما يحدد إذا القياس داخل الصالة أو خارجها.",{...R,x:M,y:6.0,w:W-2*M,h:0.5,fontSize:13,color:"4A423C"});
s.addNotes("الدراسة نشرت في 2020 وقاست متوسط WBGT 32.46 درجة لعمال مصنع حديد في الجبيل، فوق حدود ACGIH، و24.3% في منطقة الخطر حسب مؤشر الإجهاد الحراري.");

// 2c who
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("لمين قَيْظ؟", { placeholder: "title" });
const who=[["مصانع حارة","D9480F",["مصافي النفط والبتروكيماويات","الحديد والصهر","الإسمنت","البلاستيك","الزجاج"]],
 ["أماكن حارة حتى في المصنع المكيف","F08C3A",["رصيف التحميل","جنب الأفران","الساحات المكشوفة","المستودعات"]],
 ["ما يحتاجه","2F6F8A",["المكاتب","غرف التحكم","خطوط الأغذية والأدوية المكيفة"]]];
who.forEach(([t,c,items],i)=>{const cw=(W-2*M-0.8)/3,x=W-M-cw-i*(cw+0.4),y=1.6;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE,{x,y,w:cw,h:4.45,fill:{color:"F3EEE8"},line:{color:"F3EEE8"},rectRadius:0.12});
  s.addShape(pres.shapes.OVAL,{x:x+cw/2-0.35,y:y+0.3,w:0.7,h:0.7,fill:{color:c},line:{color:c}});
  s.addText(t,{...R,align:"center",x:x+0.2,y:y+1.1,w:cw-0.4,h:0.9,fontSize:20,bold:true,color:C.text1,valign:"middle"});
  s.addText(items.map((it,j)=>({text:it,options:{breakLine:j<items.length-1,paraSpaceAfter:10}})),{...R,align:"center",x:x+0.2,y:y+2.05,w:cw-0.4,h:2.2,fontSize:17,color:"1F1A17",valign:"top"});});
s.addText("قَيْظ يشتغل في الأماكن الحارة بس، مو في كل المصنع.",{...R,x:M,y:6.2,w:W-2*M,h:0.55,fontSize:18,bold:true,color:C.accent1});
s.addNotes("القائمة تقدير من طبيعة كل صناعة، مو إحصائية. المصافي ومصانع البتروكيماويات فيها أفران ومناطق مكشوفة وعمالها يلبسون معدات ثقيلة. الدليل المقاس الوحيد عندنا هو دراسة مصنع الحديد في الجبيل.");

// 3 gap
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("بحث من الرياض طلب هالخطوة بالاسم", { placeholder: "title" });
s.addShape(pres.shapes.ROUNDED_RECTANGLE,{x:W-M-4.2,y:1.7,w:4.2,h:4.3,fill:{color:"F3EEE8"},line:{color:"F3EEE8"},rectRadius:0.15});
s.addText("85",{x:W-M-4.2,y:2.0,w:4.2,h:1.6,fontSize:96,bold:true,color:C.accent1,align:"center",isTextBox:true});
s.addText("عاملًا في الرياض سألهم البحث عن الحر ومعدات السلامة (أغسطس 2026)",{...R,align:"center",x:W-M-4.0,y:3.7,w:3.8,h:1.4,fontSize:17,color:C.text1});
const gaps=[["ما قاس الحرارة","اعتمد على أسئلة، بدون مؤشر الإجهاد الحراري."],["ما صوّر ولا راقب آليًا","الملاحظات كانت ملخصات يدوية."],["وكتب الخطوة الجاية","ربط ملاحظة المعدات بقياس الحرارة، وهذا اللي يسويه قَيْظ."]];
gaps.forEach(([t,d],i)=>{const y=1.75+i*1.45;
  s.addShape(pres.shapes.OVAL,{x:W-M-4.75,y:y+0.12,w:0.3,h:0.3,fill:{color:i==2?"2B7A4B":"D9480F"},line:{color:i==2?"2B7A4B":"D9480F"}});
  s.addText(t,{...R,x:M,y,w:W-2*M-5.0,h:0.55,fontSize:20,bold:true,color:C.text1});
  s.addText(d,{...R,x:M,y:y+0.55,w:W-2*M-5.0,h:0.6,fontSize:16,color:"4A423C"});});
s.addText("المصدر: preprints.org/manuscript/202608.1501 — البحث على عمال بناء، وقَيْظ ينقله للمصانع.",{...R,x:M,y:6.35,w:W-2*M,h:0.4,fontSize:11,color:"4A423C"});
s.addNotes("البحث نشر في أغسطس 2026، على 85 عاملًا في البناء في الرياض. قال بوضوح إنه ما قاس الحرارة، وإن الخطوة الجاية ربط ملاحظة المعدات بقياس الحرارة.");


// 3b originality
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("الموجود اليوم، والجديد في قَيْظ", { placeholder: "title" });
const cols=[["الموجود اليوم","F3EEE8","1F1A17",["كاميرات تكشف الخوذة والسترة، وتسجل مخالفة","حساسات تقيس حرارة المصنع وتنبّه للراحة (مثل Perry Weather)","بحث الرياض: أسئلة للعمال بدون قياس"]],
            ["الجديد في قَيْظ","1F1A17","FFFFFF",["يربط الاثنين في نفس المكان ونفس الدقيقة","يعطي لكل منطقة نقطة انكسار: الدرجة اللي يبدأ عندها خلع المعدات","يحوّل المخالفة لتوصية تبريد بدل العقوبة"]]];
cols.forEach(([t,bg,fg,items],i)=>{const cw=(W-2*M-0.4)/2,x=W-M-cw-i*(cw+0.4);
  s.addShape(pres.shapes.ROUNDED_RECTANGLE,{x,y:1.6,w:cw,h:4.6,fill:{color:bg},line:{color:bg},rectRadius:0.12});
  s.addText(t,{...R,x:x+0.35,y:1.8,w:cw-0.7,h:0.6,fontSize:22,bold:true,color:i?"D9480F":fg});
  items.forEach((it,j)=>{const yy=2.6+j*1.15;
    s.addShape(pres.shapes.OVAL,{x:x+cw-0.6,y:yy+0.12,w:0.22,h:0.22,fill:{color:"D9480F"},line:{color:"D9480F"}});
    s.addText(it,{...R,x:x+0.35,y:yy,w:cw-1.1,h:1.0,fontSize:16,color:fg,valign:"top"});});});
s.addText("بحثنا عن منتجات وأبحاث تربط الاثنين في المصانع وما لقينا، وهذا ما يثبت إنه ما انسوى.",{...R,x:M,y:6.35,w:W-2*M,h:0.4,fontSize:13,italic:true,color:"4A423C"});

// 4 how
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("كيف يشتغل قَيْظ: أربع خطوات", { placeholder: "title" });
const steps=[["الكاميرا","تكشف كل دقيقة: خوذة؟ كمامة؟ قفازات؟"],["الحساس","حرارة ورطوبة في كل منطقة، فيحسب الإجهاد الحراري."],["الربط","لكل منطقة وساعة: نسبة اللبس، والدرجة اللي تبدأ تنزل عندها."],["التوصية","وين يبرّد المصنع أول: شفط الهواء الحار، أو مظلة، أو وقت راحة."]];
const cw=(W-2*M-3*0.35)/4;
steps.forEach(([t,d],i)=>{const x=W-M-cw-i*(cw+0.35),y=1.9;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE,{x,y,w:cw,h:3.6,fill:{color:"F3EEE8"},line:{color:"F3EEE8"},rectRadius:0.12});
  circle(s,x+cw/2-0.45,y+0.35,0.9,String(i+1),["2F6F8A","C27C0E","D9480F","2B7A4B"][i]);
  s.addText(t,{...R,align:"center",x:x+0.15,y:y+1.45,w:cw-0.3,h:0.55,fontSize:20,bold:true,color:C.text1});
  s.addText(d,{...R,align:"center",x:x+0.2,y:y+2.05,w:cw-0.4,h:1.3,fontSize:15,color:"2E2824",valign:"top"});
  if(i<3) s.addText("←",{x:x-0.36,y:y+0.5,w:0.36,h:0.6,fontSize:20,color:"4A423C",align:"center",isTextBox:true,margin:0});});
s.addText("الخصوصية: قَيْظ يعدّ بس. ما يحفظ وجوه ولا أسماء، لأن الهدف إصلاح المكان مو مراقبة الشخص.",{...R,x:M,y:5.85,w:W-2*M,h:0.6,fontSize:16,bold:true,color:C.accent2});


// 4b factory map
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("مصنع تجريبي: يوليو، الساعة 2 الظهر", { placeholder: "title" });
const Z=[["الأفران والصهر",37,42,0,0,0.42,0.5],["خط الإنتاج",33,71,0.44,0,0.56,0.5],["رصيف التحميل",34,63,0,0.52,0.28,0.48],["المستودع",35,60,0.30,0.52,0.36,0.48],["التعبئة والتغليف",24,97,0.68,0.52,0.32,0.26],["غرفة التحكم",19,97,0.68,0.80,0.32,0.20]];
const mx=M,my=1.55,mw=8.4,mh=4.8;
Z.forEach(([n,w,p,x,y,ww,hh])=>{const X=mx+mw-(x+ww)*mw,Y=my+y*mh,Wd=ww*mw-0.08,Hd=hh*mh-0.08,dark=w>27,tc=dark?"FFFFFF":"1F1A17";
  s.addShape(pres.shapes.ROUNDED_RECTANGLE,{x:X,y:Y,w:Wd,h:Hd,fill:{color:heat(w)},line:{color:"FFFFFF",width:2},rectRadius:0.08});
  s.addText(n,{...R,x:X+0.12,y:Y+0.08,w:Wd-0.24,h:0.4,fontSize:14,bold:true,color:tc});
  const big=Hd>1.5; s.addText(p+"٪",{x:X,y:big?Y+Hd/2-0.35:Y+0.42,w:big?Wd:Wd-0.2,h:big?0.7:0.45,fontSize:big?36:20,bold:true,color:tc,align:big?"center":"right",isTextBox:true,margin:big?undefined:[0,8,0,0]});
  s.addText(w+"°",{x:X+0.1,y:Y+Hd-0.42,w:1,h:0.35,fontSize:13,color:tc,align:"left",isTextBox:true});});
s.addText("الرقم الكبير متوسط نسبة لبس المعدات الأربع، والصغير الإجهاد الحراري.",{...R,x:W-M-3.7,y:1.6,w:3.7,h:1.0,fontSize:16,color:C.text1,valign:"top"});
s.addText("المناطق المكيفة تبقى فوق 95٪، والأفران تنزل لـ42٪. هذا اللي يوريه قَيْظ لمدير المصنع كل ساعة.",{...R,x:W-M-3.7,y:2.8,w:3.7,h:1.6,fontSize:16,bold:true,color:C.accent1,valign:"top"});
s.addText("بيانات محاكاة من اللوحة التجريبية، وحرارة الرياض تقريبية.",{...R,x:W-M-3.7,y:5.6,w:3.7,h:0.6,fontSize:13,italic:true,color:"4A423C"});

// 5 chart
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("فوق 32 درجة، ينهار لبس المعدات", { placeholder: "title" });
const xs=[24,26,28,30,32,34,36,38,40], ys=[97,96,95,90,80,65,48,37,32];
s.addChart(pres.charts.LINE,[{name:"نسبة اللبس",labels:xs.map(x=>x+"°"),values:ys}],{x:M,y:1.55,w:8.2,h:4.9,
  chartColors:["D9480F"],lineSize:3,lineDataSymbol:"circle",lineDataSymbolSize:8,showValue:true,dataLabelPosition:"t",dataLabelFontSize:12,dataLabelColor:"1F1A17",dataLabelFormatCode:"0\"٪\"",
  valAxisMinVal:0,valAxisMaxVal:100,valAxisLabelFormatCode:"0\"٪\"",valAxisLabelColor:"4A423C",catAxisLabelColor:"4A423C",valAxisLabelFontSize:12,catAxisLabelFontSize:12,
  catAxisLabelFontFace:"+mn-lt",valAxisLabelFontFace:"+mn-lt",dataLabelFontFace:"+mn-lt",valGridLine:{color:"E3D9CC",size:0.75},catGridLine:{style:"none"},showLegend:false,
  showCatAxisTitle:true,catAxisTitle:"الإجهاد الحراري (درجة مئوية تقريبية)",catAxisTitleFontSize:12,catAxisTitleColor:"4A423C",catAxisTitleFontFace:"+mn-lt"});
s.addShape(pres.shapes.ROUNDED_RECTANGLE,{x:W-M-3.6,y:1.7,w:3.6,h:4.6,fill:{color:"F3EEE8"},line:{color:"F3EEE8"},rectRadius:0.12});
s.addText("32°",{x:W-M-3.6,y:1.95,w:3.6,h:1.3,fontSize:72,bold:true,color:C.accent1,align:"center",isTextBox:true});
s.addText("نقطة الانكسار",{...R,align:"center",x:W-M-3.4,y:3.2,w:3.2,h:0.5,fontSize:18,bold:true,color:C.text1});
s.addText("الدرجة اللي ينزل عندها اللابسين تحت 80٪. قَيْظ يحسبها لكل منطقة من القياس الحقيقي.",{...R,x:W-M-3.4,y:3.8,w:3.2,h:1.6,fontSize:15,color:"2E2824",valign:"top"});
s.addText("أرقام محاكاة لتوضيح الطريقة، مو قياسات.",{...R,x:W-M-3.4,y:5.6,w:3.2,h:0.5,fontSize:13,italic:true,color:"4A423C"});
s.addNotes("هذا منحنى محاكاة يوضح الشكل المتوقع. المشروع يقيس المنحنى الحقيقي لكل منطقة.");

// 6 camera test
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("تجربة أولى: الكاميرا تقدر تعدّ المعدات", { placeholder: "title" });
const cards=[["الخوذ","5","7","عدّ خوذتين زيادة"],["الأشخاص","13","10","فاته 3 أشخاص"],["النظارات","4","4","3 صح، فاتته وحدة وطلّع وحدة زيادة"],["الكمامات","3","5","كشف الثلاث كلها، وطلّع 2 زيادة"]];
const cw4=(W-2*M-0.9)/4;
cards.forEach(([t,a,b,n],i)=>{const x=W-M-cw4-i*(cw4+0.3),y=1.7;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE,{x,y,w:cw4,h:3.4,fill:{color:"F3EEE8"},line:{color:"F3EEE8"},rectRadius:0.12});
  s.addText(t,{...R,align:"center",x:x+0.2,y:y+0.2,w:cw4-0.4,h:0.55,fontSize:20,bold:true,color:C.text1});
  s.addText(a,{x:x+cw4/2,y:y+0.85,w:cw4/2-0.1,h:1.1,fontSize:54,bold:true,color:C.text1,align:"center",isTextBox:true});
  s.addText(b,{x:x+0.1,y:y+0.85,w:cw4/2-0.1,h:1.1,fontSize:54,bold:true,color:C.accent1,align:"center",isTextBox:true});
  s.addText("الحقيقة",{...R,align:"center",x:x+cw4/2,y:y+1.95,w:cw4/2-0.1,h:0.4,fontSize:14,color:"4A423C"});
  s.addText("النموذج",{...R,align:"center",x:x+0.1,y:y+1.95,w:cw4/2-0.1,h:0.4,fontSize:14,color:"4A423C"});
  s.addText(n,{...R,align:"center",x:x+0.15,y:y+2.45,w:cw4-0.3,h:0.75,fontSize:14,color:"2E2824"});});
s.addText("كل مجموعة 6 صور ما تدرّب عليها النموذج (Roboflow Universe). الخوذ والأشخاص: نموذج ppe-detection-with-gloves. النظارات والكمامات: نموذج cppe5 من Sanjitha (CC BY 4.0). التجربة صغيرة والمقارنة بالعدد، والأخطاء محسوبة حسب تصنيف الصور.",{...R,x:M,y:5.35,w:W-2*M,h:1.0,fontSize:14,color:"2E2824"});
s.addNotes("جرّبنا قبل cppe5 نموذجين ثانيين للكمامة والنظارة وما نجحوا: ما كشفوا ولا نظارة من 4. ممكن تصنيف الصور نفسه ناقص، فبعض الأخطاء ممكن تكون كمامات موجودة فعلًا.");

// 7 impact
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("الأثر ينقاس: نبرّد المكان ونعدّ اللابسين", { placeholder: "title" });
const imp=[["بدون تبريد","60٪","D9480F"],["مظلة وعزل للسقف (أقل بأربع درجات)","78٪","C27C0E"],["مكيف موضعي (أقل بسبع درجات)","88٪","2B7A4B"]];
imp.forEach(([t,v,c],i)=>{const x=W-M-3.85-i*4.05,y=1.8;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE,{x,y,w:3.85,h:2.7,fill:{color:"F3EEE8"},line:{color:"F3EEE8"},rectRadius:0.12});
  s.addText(v,{x,y:y+0.3,w:3.85,h:1.3,fontSize:60,bold:true,color:c,align:"center",isTextBox:true});
  s.addText(t,{...R,align:"center",x:x+0.2,y:y+1.7,w:3.45,h:0.8,fontSize:16,color:C.text1});});
s.addText("مثال محاكاة: المستودع في يوليو الساعة 2 الظهر، متوسط نسبة لبس المعدات الأربع.",{...R,x:M,y:4.7,w:W-2*M,h:0.45,fontSize:14,italic:true,color:"4A423C"});
s.addText("ثلاثة أرقام نقيسها في المصنع: نسبة اللبس قبل التبريد وبعده، ونقطة الانكسار لكل منطقة، والإصابات في المناطق الحارة على مدى أشهر.",{...R,x:M,y:5.3,w:W-2*M,h:0.9,fontSize:16,bold:true,color:C.text1});


// 7b privacy
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("الخصوصية والأخلاقيات", { placeholder: "title" });
const pv=[["يعدّ بس","ما يحفظ وجوه ولا أسماء، ولا يعرف مين العامل."],["للمكان مو للشخص","النتيجة توصية تبريد، مو قائمة مخالفين."],["بموافقة","التجربة تكون بموافقة المصنع وإعلام العمال."],["الصور ما تنحفظ","الكاميرا تحلل الصورة وتحفظ العدد بس."]];
pv.forEach(([t,d],i)=>{const cw=(W-2*M-0.4)/2,x=W-M-cw-(i%2)*(cw+0.4),y=1.7+Math.floor(i/2)*2.25;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE,{x,y,w:cw,h:2.0,fill:{color:"F3EEE8"},line:{color:"F3EEE8"},rectRadius:0.12});
  circle(s,x+cw-1.05,y+0.35,0.7,"✓","2F6F8A");
  s.addText(t,{...R,x:x+0.3,y:y+0.35,w:cw-1.5,h:0.6,fontSize:20,bold:true,color:C.text1});
  s.addText(d,{...R,x:x+0.3,y:y+1.0,w:cw-0.6,h:0.8,fontSize:16,color:"2E2824"});});


// 7c security
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("قَيْظ محمي من الاختراق", { placeholder: "title" });
const scs=[["الصور ما تطلع من المصنع","الكاميرا تحلل الصورة على جهاز داخل المصنع، وتحفظ الأعداد بس."],
 ["شبكة منفصلة","قَيْظ على شبكة غير شبكة تشغيل المكائن، فلو انخترق ما يوصل للمكائن."],
 ["اتصال مشفّر","البيانات بين الحساسات واللوحة تنتقل مشفّرة."],
 ["صلاحيات محدودة","مدير السلامة يشوف اللوحة بس، وما يقدر يعدّل البيانات."]];
scs.forEach(([t,d],i)=>{const cw=(W-2*M-0.4)/2,x=W-M-cw-(i%2)*(cw+0.4),y=1.6+Math.floor(i/2)*1.95;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE,{x,y,w:cw,h:1.75,fill:{color:"F3EEE8"},line:{color:"F3EEE8"},rectRadius:0.12});
  circle(s,x+cw-0.95,y+0.3,0.6,String(i+1),"1F1A17");
  s.addText(t,{...R,x:x+0.3,y:y+0.28,w:cw-1.4,h:0.55,fontSize:19,bold:true,color:C.text1});
  s.addText(d,{...R,x:x+0.3,y:y+0.9,w:cw-0.6,h:0.7,fontSize:15,color:"2E2824"});});
s.addShape(pres.shapes.ROUNDED_RECTANGLE,{x:M,y:5.6,w:W-2*M,h:0.95,fill:{color:"1F1A17"},line:{color:"1F1A17"},rectRadius:0.12});
s.addText("خطر خاص بالذكاء الاصطناعي: ممكن أحد يخدع الكاميرا برقعة مطبوعة تخليها تشوف خوذة مو موجودة. اشتغلنا قبل على حماية أنظمة الرؤية من هالنوع من الهجمات، ونقدر نطبقه هنا.",{...R,x:M+0.3,y:5.65,w:W-2*M-0.6,h:0.85,fontSize:15,color:"FFFFFF",valign:"middle"});
s.addNotes("هذي إجراءات مقترحة للتصميم، مو مجرّبة للحين. الشغل السابق المقصود هو مشروع NeuroShield للدفاع ضد الرقع العدائية.");

// 8 next
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("الخطوات الجاية", { placeholder: "title" });
const nx=[["نموذج واحد لكل المعدات","ندرّب نموذج واحد على صور من المصنع نفسه، يكشف الخوذة والكمامة والنظارة مع بعض."],["تجربة في مصنع واحد","كاميرا وحساس في منطقتين: حارة وباردة، لمدة أسبوعين."],["نقيس نقطة الانكسار الحقيقية","ونجرّب تبريد منطقة وحدة ونقارن نسبة اللبس قبل وبعد."]];
nx.forEach(([t,d],i)=>{const y=1.75+i*1.55;
  circle(s,W-M-0.9,y,0.9,String(i+1),"2F6F8A");
  s.addText(t,{...R,x:M,y:y-0.05,w:W-2*M-1.2,h:0.55,fontSize:22,bold:true,color:C.text1});
  s.addText(d,{...R,x:M,y:y+0.5,w:W-2*M-1.2,h:0.5,fontSize:17,color:"4A423C"});});


// 8b judges
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("أسئلة متوقعة من الحكام", { placeholder: "title" });
const qa=[["ليش ما تعاقبون العامل وبس؟","العقوبة ما تحل السبب، والعامل بيرجع يشيلها لو المكان حار."],["وش الجديد؟ كشف الخوذة موجود.","الجديد إننا نربطه بالحرارة عشان نعرف السبب، وهذي الخطوة اللي طلبها بحث الرياض."],["جربتيه في مصنع؟","لا، للحين. جربنا الكاميرا على صور، والخطوة الجاية تجربة في مصنع واحد."]];
qa.forEach(([q,a],i)=>{const y=1.65+i*1.6;
  s.addText(q,{...R,x:M,y,w:W-2*M,h:0.55,fontSize:20,bold:true,color:C.accent1});
  s.addText(a,{...R,x:M,y:y+0.6,w:W-2*M,h:0.7,fontSize:16,color:C.text1});});

// 8c sources
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("المصادر", { placeholder: "title" });
const src=[["بحث الحر ومعدات السلامة على عمال بناء في الرياض (أغسطس 2026)","preprints.org/manuscript/202608.1501"],
 ["دراسة الإجهاد الحراري لعمال الحديد في الجبيل، مجلة JEOH، 2020","informaticsjournals.co.in/index.php/JEOH/article/view/24661"],
 ["قرار حظر العمل تحت أشعة الشمس، وزارة الموارد البشرية والتنمية الاجتماعية","hrsd.gov.sa"],
 ["قياس الإجهاد الحراري داخل المصانع، Perry Weather","perryweather.com/use-cases/manufacturing-indoor-heat-stress"],
 ["نموذج كشف معدات السلامة ومجموعة صور الاختبار، Roboflow Universe","universe.roboflow.com/ppe-detection-82plm/ppe-detection-with-gloves"],
 ["دليل هاكاثون صناعيو المستقبل، النسخة الرابعة 2026، تعليم الرياض",""]];
src.forEach(([t,u],i)=>{const y=1.5+i*0.85;
  s.addText(t,{...R,x:M,y,w:W-2*M,h:0.45,fontSize:17,bold:true,color:C.text1});
  if(u) s.addText(u,{x:M,y:y+0.42,w:W-2*M,h:0.38,fontSize:14,color:"2F6F8A",align:"right",isTextBox:true});});

// 9 close
s = pres.addSlide({ masterName: "DARK" });
s.addImage({path:"../logo/qayz-mark-light-crop.png",x:(W-3.0)/2,y:1.2,w:3.0,h:3.0*255/432,altText:"شعار قَيْظ: خوذة سلامة فيها ترمومتر"});
s.addText("قَيْظ", { ...CT, x: M-0.01, y: 3.3, w: W-2*M, h: 1.75, fontSize: 96, bold: true, color: "D9480F" });
s.addText("نبرّد المكان، بدل ما نعاقب العامل.", { ...CT, x: M, y: 5.25, w: W-2*M, h: 0.75, fontSize: 29, bold: true, color: "F08C3A" });
s.addText("ديما ماجد المعارك · هاكاثون صناعيو المستقبل 2026", { ...CT, x: M, y: 6.8, w: W-2*M, h: 0.45, fontSize: 14, color: "B8ADA3" });

(async()=>{await pres.writeFile({fileName:"qayz.pptx"});await applyTheme("qayz.pptx",THEME);console.log("ok")})();
