const PPTXGenJS = require('pptxgenjs');

const pptx = new PPTXGenJS();
pptx.layout = 'LAYOUT_WIDE'; // 13.333 x 7.5
pptx.author = 'OpenClaw';
pptx.company = 'OpenClaw';
pptx.subject = 'Effekttariffkartläggning';
pptx.title = 'Effekttariffkartläggning – övergripande analys och teknisk implementering';
pptx.lang = 'sv-SE';
pptx.theme = {
  headFontFace: 'Aptos Display',
  bodyFontFace: 'Aptos',
  lang: 'sv-SE'
};

const C = {
  navy: '16324F',
  blue: '2F6690',
  teal: '3A7D7C',
  light: 'EEF4F8',
  pale: 'F7FAFC',
  text: '1F2937',
  muted: '5B6573',
  green: '2E8B57',
  amber: 'C58917',
  red: 'C0392B',
  border: 'D6E0E8',
  white: 'FFFFFF'
};

function addTitle(slide, title, subtitle='') {
  slide.addShape(pptx.ShapeType.rect, { x:0, y:0, w:13.333, h:0.65, fill:{color:C.navy}, line:{color:C.navy} });
  slide.addText(title, { x:0.45, y:0.14, w:8.8, h:0.26, fontFace:'Aptos Display', fontSize:24, bold:true, color:C.white });
  if (subtitle) {
    slide.addText(subtitle, { x:0.46, y:0.39, w:8.8, h:0.16, fontSize:9, color:'DCE8F2' });
  }
}

function addFooter(slide, page) {
  slide.addText(String(page), { x:12.75, y:7.05, w:0.25, h:0.15, align:'right', fontSize:9, color:C.muted });
}

function addBullets(slide, items, opts={}) {
  const x = opts.x ?? 0.55;
  const y = opts.y ?? 1.1;
  const w = opts.w ?? 5.4;
  const h = opts.h ?? 5.5;
  const fontSize = opts.fontSize ?? 17;
  const runs = [];
  items.forEach((t) => {
    runs.push({ text: t, options: { bullet: { indent: 14 }, hanging: 3, breakLine: true } });
  });
  slide.addText(runs, {
    x, y, w, h,
    fontFace: 'Aptos',
    fontSize,
    color: C.text,
    valign: 'top',
    paraSpaceAfterPt: 10,
    margin: 3,
    breakLine: true,
    fit: 'shrink'
  });
}

function addBox(slide, x, y, w, h, text, fill, options={}) {
  slide.addShape(pptx.ShapeType.roundRect, { x, y, w, h, rectRadius:0.06, fill:{color:fill}, line:{color: options.lineColor || fill, pt:1.2} });
  slide.addText(text, {
    x:x+0.08, y:y+0.06, w:w-0.16, h:h-0.12,
    align:'center', valign:'mid',
    fontFace:'Aptos', fontSize: options.fontSize || 12,
    bold: options.bold ?? true,
    color: options.color || C.text,
    fit:'shrink', margin:2
  });
}

function arrow(slide, x, y, w, h) {
  slide.addShape(pptx.ShapeType.chevron, { x, y, w, h, fill:{color:C.blue}, line:{color:C.blue} });
}

// Slide 1
{
  const s = pptx.addSlide();
  s.background = { color: C.pale };
  addTitle(s, 'Effekttariffkartläggning', 'Övergripande analys och teknisk implementering');

  addBullets(s, [
    'Målet är att inhämta strukturerad effekttariffdata från elnätsbolagens hemsidor i SE3 och SE4.',
    'Tariffdatan kombineras med nätstationsdata och närområdesdata från OSM via Overpass API.',
    'Underlaget används för att ta fram räkneexempel som elnätsbolagen kan verifiera.',
    'Resultatet kopplas vidare till BESS-pipelinen för analys, rangordning och export.'
  ], { x:0.55, y:1.15, w:5.55, h:4.7, fontSize:18 });

  s.addText('Målbild och datakällor', { x:7.15, y:1.0, w:3.8, h:0.3, fontSize:18, bold:true, color:C.navy });
  addBox(s, 7.2, 1.55, 2.15, 0.8, 'Elnätsbolagens\nhemsidor', 'DDEAF4');
  addBox(s, 10.1, 1.55, 2.15, 0.8, 'OSM /\nOverpass API', 'DFF3F2');
  arrow(s, 9.45, 1.8, 0.45, 0.28);
  s.addShape(pptx.ShapeType.line, { x:8.27, y:2.38, w:0, h:0.6, line:{color:C.blue, pt:1.5, beginArrowType:'none', endArrowType:'triangle'} });
  s.addShape(pptx.ShapeType.line, { x:11.17, y:2.38, w:0, h:0.6, line:{color:C.blue, pt:1.5, beginArrowType:'none', endArrowType:'triangle'} });
  addBox(s, 8.55, 3.1, 2.95, 0.9, 'Strukturerad analysmodell', 'E8EEF9', { color:C.navy });
  s.addShape(pptx.ShapeType.line, { x:10.03, y:4.02, w:0, h:0.55, line:{color:C.blue, pt:1.5, endArrowType:'triangle'} });
  addBox(s, 8.35, 4.7, 3.35, 1.0, 'Räkneexempel, analys och kandidatunderlag', 'EAF5EA', { color:C.green, fontSize:14 });

  s.addNotes(`
[Målbild]
Arbetet fokuserar på att strukturera effekttariffdata från elnätsbolag i SE3 och SE4, kombinera den med geodata och skapa ett underlag som går att använda för räkneexempel, verifiering och vidare analys i BESS-pipelinen.
`);
  addFooter(s, 1);
}

// Slide 2
{
  const s = pptx.addSlide();
  s.background = { color: C.white };
  addTitle(s, 'Teknisk lösning och pipeline', 'Verktyg, körsätt och huvudsakligt arbetsflöde');

  addBullets(s, [
    'Crawlee används för crawling-orkestrering, köhantering och återförsök.',
    'PlaywrightCrawler används för att rendera JavaScript och interagera med dynamiskt innehåll.',
    'OpenAI används för semantisk extraktion till strukturerad JSON när deterministisk metod inte räcker.',
    'MongoDB används för direkt persistens per källa/sida. Pipelinen körs via CLI i terminalen.'
  ], { x:0.55, y:1.15, w:5.35, h:5.2, fontSize:17 });

  s.addText('Övergripande workflow', { x:6.35, y:1.02, w:3.1, h:0.28, fontSize:18, bold:true, color:C.navy });
  const steps = [
    'Fetch\npage',
    'Renderad\nDOM',
    'Kandidat-\nmaterial',
    'Signal-\ndetektion',
    'Sid-\nklassificering',
    'Kuraterad\ntext',
    'Extraktions-\nsteg',
    'Validering',
    'MongoDB\nupsert'
  ];
  let x = 6.35;
  steps.forEach((step, i) => {
    addBox(s, x, 2.05, 0.95, 0.82, step, i < 5 ? 'EAF1F7' : (i < 7 ? 'EEF3DA' : 'EAF5EA'), { fontSize:11 });
    if (i < steps.length - 1) arrow(s, x + 0.99, 2.3, 0.32, 0.22);
    x += 1.28;
  });

  addBox(s, 7.25, 3.5, 1.55, 0.65, 'Crawlee', 'DDEAF4', { fontSize:13, color:C.navy });
  addBox(s, 8.95, 3.5, 1.8, 0.65, 'Playwright', 'DDEAF4', { fontSize:13, color:C.navy });
  addBox(s, 10.95, 3.5, 1.55, 0.65, 'OpenAI', 'F8E9D2', { fontSize:13, color:C.text });
  addBox(s, 8.9, 4.45, 2.2, 0.72, 'MongoDB', 'EAF5EA', { fontSize:14, color:C.green });
  s.addShape(pptx.ShapeType.line, { x:8.02, y:2.88, w:0, h:0.52, line:{color:C.blue, pt:1.1, endArrowType:'triangle'} });
  s.addShape(pptx.ShapeType.line, { x:9.85, y:2.88, w:0, h:0.52, line:{color:C.blue, pt:1.1, endArrowType:'triangle'} });
  s.addShape(pptx.ShapeType.line, { x:11.7, y:2.88, w:0, h:0.52, line:{color:C.blue, pt:1.1, endArrowType:'triangle'} });
  s.addShape(pptx.ShapeType.line, { x:10.0, y:4.16, w:0, h:0.24, line:{color:C.blue, pt:1.1, endArrowType:'triangle'} });

  s.addNotes(`
[Teknisk lösning]
Pipeline-flödet börjar med att en sida hämtas och renderas. Därefter samlas kandidatmaterial in, signaler upptäcks, sidan klassificeras och rätt extraktionsnivå väljs. Resultatet valideras innan det sparas i MongoDB.
`);
  addFooter(s, 2);
}

// Slide 3
{
  const s = pptx.addSlide();
  s.background = { color: C.pale };
  addTitle(s, 'Klassificering och extraktionsstrategi', 'Beslutsstyrd väg från rå sida till strukturerad tariffdata');

  s.addText('Sidklassificering', { x:0.6, y:1.0, w:2.6, h:0.3, fontSize:18, bold:true, color:C.navy });
  addBox(s, 0.8, 1.55, 2.2, 0.72, '0 – Felmeddelande\nRetry / fail', 'FBE4E2', { color:C.red, fontSize:14 });
  addBox(s, 0.8, 2.45, 2.2, 0.72, '1 – Generisk sida\nLåg prioritet', 'F8F0D8', { color:C.amber, fontSize:14 });
  addBox(s, 0.8, 3.35, 2.2, 0.72, '2 – Tariffsida\nHög relevans', 'EAF5EA', { color:C.green, fontSize:14 });
  addBox(s, 0.8, 4.25, 2.2, 0.72, '3 – Interaktion krävs\nDolt/dynamiskt innehåll', 'DDEAF4', { color:C.navy, fontSize:13 });

  s.addText('Extraktionssteg', { x:3.7, y:1.0, w:2.6, h:0.3, fontSize:18, bold:true, color:C.navy });
  addBox(s, 3.75, 1.7, 2.25, 0.85, 'Tier 1\nDeterministisk extraktion\nRegex + kurering', 'EAF1F7', { fontSize:13 });
  addBox(s, 3.75, 2.9, 2.25, 0.85, 'Tier 2\nLLM-baserad extraktion\nSemantik → JSON', 'F8E9D2', { fontSize:13 });
  addBox(s, 3.75, 4.1, 2.25, 0.85, 'Tier 3\nAgentisk browserautomation\nKlick, scroll, tangenttryck', 'DDEAF4', { fontSize:12 });
  s.addShape(pptx.ShapeType.line, { x:3.0, y:4.6, w:0.6, h:-2.05, line:{color:C.blue, pt:1.2, beginArrowType:'none', endArrowType:'triangle'} });

  s.addText('Varför flera nivåer?', { x:6.45, y:1.0, w:2.8, h:0.3, fontSize:18, bold:true, color:C.navy });
  addBullets(s, [
    'Kostnad och tillförlitlighet balanseras stegvis.',
    'En enkel sida ska inte behöva tung agentisk automation.',
    'Komplexa sidor med dolt innehåll kräver interaktion för att HTML ska genereras.',
    'Systemet ska vara evidensbaserat och inte spekulera i saknad tariffdata.'
  ], { x:6.35, y:1.4, w:6.1, h:3.6, fontSize:16 });

  s.addNotes(`
[Klassificering]
Sidan avgör först vilken typ av innehåll som verkar finnas. Därefter väljs rätt extraktionsnivå. Det viktiga här är att metoden inte ska gissa fram data, utan bara extrahera sådant som faktiskt kan beläggas i källmaterialet.
`);
  addFooter(s, 3);
}

// Slide 4
{
  const s = pptx.addSlide();
  s.background = { color: C.white };
  addTitle(s, 'Validering, output och slutsatser', 'Från extraktion till analysunderlag och kandidaturval');

  addBullets(s, [
    'Varje sida får en tillförlitlighetsbedömning: accepterad, delvis accepterad, bör granskas eller misslyckad.',
    'Varje dokument sparas direkt i MongoDB och sammanställs därefter till JSON.',
    'Webbskrapnings-pipelinen ansluts vidare till BESS-pipelinen och exporteras till Excel.',
    'Resultatet används för elnätsstationer, områdesfaktorer, effekttariffer, scoring och toppkandidater.',
    'Styrkan i modellen är att den undviker spekulation: saknad data rapporteras som saknad data.'
  ], { x:0.55, y:1.15, w:5.55, h:5.2, fontSize:17 });

  s.addText('Valideringsnivåer', { x:6.45, y:1.0, w:2.8, h:0.3, fontSize:18, bold:true, color:C.navy });
  addBox(s, 6.55, 1.55, 1.45, 0.58, 'Accepterad', 'EAF5EA', { color:C.green, fontSize:13 });
  addBox(s, 8.15, 1.55, 1.75, 0.58, 'Delvis accepterad', 'EEF3DA', { color:C.text, fontSize:12 });
  addBox(s, 10.1, 1.55, 1.45, 0.58, 'Bör granskas', 'F8F0D8', { color:C.amber, fontSize:13 });
  addBox(s, 11.7, 1.55, 1.05, 0.58, 'Misslyckad', 'FBE4E2', { color:C.red, fontSize:12 });

  s.addText('Outputflöde', { x:6.45, y:2.45, w:2.0, h:0.3, fontSize:18, bold:true, color:C.navy });
  const flow = [
    ['Extraktion', 'EAF1F7'],
    ['Validering', 'EEF3DA'],
    ['MongoDB', 'EAF5EA'],
    ['JSON-export', 'DDEAF4'],
    ['BESS-pipeline', 'F8E9D2'],
    ['Excel + scoring', 'EAF5EA']
  ];
  let x = 6.55;
  flow.forEach((f, i) => {
    addBox(s, x, 3.15, 1.25, 0.78, f[0], f[1], { fontSize:12 });
    if (i < flow.length - 1) arrow(s, x + 1.27, 3.42, 0.32, 0.22);
    x += 1.6;
  });

  s.addText('Exempel på extraherat dokument', { x:6.45, y:4.45, w:3.2, h:0.25, fontSize:16, bold:true, color:C.navy });
  addBox(s, 6.55, 4.85, 5.65, 1.35,
    'Norrtälje Energi AB | SE3\nTariffmodell: Effekttariff\nEffektavgift: 69,20 kr/kW/månad\nStatus: partial | Confidence score: 0,45',
    'F7FAFC', { fontSize:13, bold:false, color:C.text, lineColor:C.border });

  s.addNotes(`
[Validering och output]
Efter extraktion kvalitetssäkras varje dokument. Därefter sparas det i MongoDB, byggs ut till JSON och förs vidare till BESS-pipelinen som producerar ett mer komplett analysunderlag, inklusive scoring och toppkandidater.
`);
  addFooter(s, 4);
}

pptx.writeFile({ fileName: 'C:/Users/Joakim/.openclaw/workspace/presentations/Effekttariffkartlaggning_SE3_SE4.pptx' });
