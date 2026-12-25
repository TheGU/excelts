import { declaration } from './xml.js';

const scriptFonts = [
  ['Jpan', 'ＭＳ Ｐゴシック'],
  ['Hang', '맑은 고딕'],
  ['Hans', '宋体'],
  ['Hant', '新細明體'],
  ['Arab', 'Times New Roman', 'Arial'],
  ['Hebr', 'Times New Roman', 'Arial'],
  ['Thai', 'Tahoma'],
  ['Ethi', 'Nyala'],
  ['Beng', 'Vrinda'],
  ['Gujr', 'Shruti'],
  ['Khmr', 'MoolBoran', 'DaunPenh'],
  ['Knda', 'Tunga'],
  ['Guru', 'Raavi'],
  ['Cans', 'Euphemia'],
  ['Cher', 'Plantagenet Cherokee'],
  ['Yiii', 'Microsoft Yi Baiti'],
  ['Tibt', 'Microsoft Himalaya'],
  ['Thaa', 'MV Boli'],
  ['Deva', 'Mangal'],
  ['Telu', 'Gautami'],
  ['Taml', 'Latha'],
  ['Syrc', 'Estrangelo Edessa'],
  ['Orya', 'Kalinga'],
  ['Mlym', 'Kartika'],
  ['Laoo', 'DokChampa'],
  ['Sinh', 'Iskoola Pota'],
  ['Mong', 'Mongolian Baiti'],
  ['Viet', 'Times New Roman', 'Arial'],
  ['Uigh', 'Microsoft Uighur'],
  ['Geor', 'Sylfaen'],
] as const;

const colors = [
  '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>',
  '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>',
  '<a:dk2><a:srgbClr val="1F497D"/></a:dk2>',
  '<a:lt2><a:srgbClr val="EEECE1"/></a:lt2>',
  ...['4F81BD', 'C0504D', '9BBB59', '8064A2', '4BACC6', 'F79646'].map(
    (color, index) => `<a:accent${index + 1}><a:srgbClr val="${color}"/></a:accent${index + 1}>`,
  ),
  '<a:hlink><a:srgbClr val="0000FF"/></a:hlink>',
  '<a:folHlink><a:srgbClr val="800080"/></a:folHlink>',
].join('');

function fontSet(kind: 'major' | 'minor') {
  const latin = kind === 'major' ? 'Cambria' : 'Calibri';
  const fallbacks = scriptFonts
    .map(
      ([script, major, minor = major]) =>
        `<a:font script="${script}" typeface="${kind === 'major' ? major : minor}"/>`,
    )
    .join('');
  return `<a:${kind}Font><a:latin typeface="${latin}"/><a:ea typeface=""/><a:cs typeface=""/>${fallbacks}</a:${kind}Font>`;
}

const solid = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
function stop(position: number, saturation: number, tint?: number, shade?: number) {
  return [
    `<a:gs pos="${position}"><a:schemeClr val="phClr">`,
    tint === undefined ? '' : `<a:tint val="${tint}"/>`,
    shade === undefined ? '' : `<a:shade val="${shade}"/>`,
    `<a:satMod val="${saturation}"/></a:schemeClr></a:gs>`,
  ].join('');
}

function gradient(stops: string[], direction: string) {
  return `<a:gradFill rotWithShape="1"><a:gsLst>${stops.join('')}</a:gsLst>${direction}</a:gradFill>`;
}
function circle(top: number, bottom: number) {
  return `<a:path path="circle"><a:fillToRect l="50000" t="${top}" r="50000" b="${bottom}"/></a:path>`;
}
const fills = [
  solid,
  gradient(
    [stop(0, 300000, 50000), stop(35000, 300000, 37000), stop(100000, 350000, 15000)],
    '<a:lin ang="16200000" scaled="1"/>',
  ),
  gradient(
    [stop(0, 130000, 100000, 100000), stop(100000, 350000, 50000, 100000)],
    '<a:lin ang="16200000" scaled="0"/>',
  ),
].join('');
const backgrounds = [
  solid,
  gradient(
    [
      stop(0, 350000, 40000),
      stop(40000, 350000, 45000, 99000),
      stop(100000, 255000, undefined, 20000),
    ],
    circle(-80000, 180000),
  ),
  gradient([stop(0, 300000, 80000), stop(100000, 200000, undefined, 30000)], circle(50000, 50000)),
].join('');

const thinLine =
  '<a:solidFill><a:schemeClr val="phClr"><a:shade val="95000"/><a:satMod val="105000"/></a:schemeClr></a:solidFill>';
const lines = [9525, 25400, 38100]
  .map(
    (width, index) =>
      `<a:ln w="${width}" cap="flat" cmpd="sng" algn="ctr">${index === 0 ? thinLine : solid}<a:prstDash val="solid"/></a:ln>`,
  )
  .join('');

const bevel = [
  '<a:scene3d><a:camera prst="orthographicFront"><a:rot lat="0" lon="0" rev="0"/></a:camera>',
  '<a:lightRig rig="threePt" dir="t"><a:rot lat="0" lon="0" rev="1200000"/></a:lightRig></a:scene3d>',
  '<a:sp3d><a:bevelT w="63500" h="25400"/></a:sp3d>',
].join('');
function shadow(distance: number, alpha: number, depth = '') {
  return [
    '<a:effectStyle><a:effectLst>',
    `<a:outerShdw blurRad="40000" dist="${distance}" dir="5400000" rotWithShape="0">`,
    `<a:srgbClr val="000000"><a:alpha val="${alpha}"/></a:srgbClr>`,
    `</a:outerShdw></a:effectLst>${depth}</a:effectStyle>`,
  ].join('');
}
const effects = [shadow(20000, 38000), shadow(23000, 35000), shadow(23000, 35000, bevel)].join('');

function objectDefaults(
  kind: 'sp' | 'ln',
  line: number,
  fill: number,
  effect: number,
  color: string,
) {
  return [
    `<a:${kind}Def><a:spPr/><a:bodyPr/><a:lstStyle/><a:style>`,
    `<a:lnRef idx="${line}"><a:schemeClr val="accent1"/></a:lnRef>`,
    `<a:fillRef idx="${fill}"><a:schemeClr val="accent1"/></a:fillRef>`,
    `<a:effectRef idx="${effect}"><a:schemeClr val="accent1"/></a:effectRef>`,
    `<a:fontRef idx="minor"><a:schemeClr val="${color}"/></a:fontRef>`,
    `</a:style></a:${kind}Def>`,
  ].join('');
}

export const fontScheme = `<a:fontScheme name="Office">${fontSet('major')}${fontSet('minor')}</a:fontScheme>`;
/** The children of a format scheme in schema order. */
export const formatLists = {
  fillStyleLst: `<a:fillStyleLst>${fills}</a:fillStyleLst>`,
  lnStyleLst: `<a:lnStyleLst>${lines}</a:lnStyleLst>`,
  effectStyleLst: `<a:effectStyleLst>${effects}</a:effectStyleLst>`,
  bgFillStyleLst: `<a:bgFillStyleLst>${backgrounds}</a:bgFillStyleLst>`,
};

/** Office defaults observed in ExcelJS 4.4.0 streaming output. */
export const officeTheme = [
  declaration,
  '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">',
  '<a:themeElements>',
  `<a:clrScheme name="Office">${colors}</a:clrScheme>`,
  fontScheme,
  '<a:fmtScheme name="Office">',
  ...Object.values(formatLists),
  '</a:fmtScheme></a:themeElements><a:objectDefaults>',
  objectDefaults('sp', 1, 3, 2, 'lt1'),
  objectDefaults('ln', 2, 0, 1, 'tx1'),
  '</a:objectDefaults><a:extraClrSchemeLst/></a:theme>',
].join('');
