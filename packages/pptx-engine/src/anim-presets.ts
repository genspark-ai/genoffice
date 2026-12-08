/**
 * PowerPoint's animation presets beyond the hand-written ones in animation.ts: each
 * entry is the behaviour list PowerPoint itself writes for the effect on a shape, so a
 * chosen effect is saved the way PowerPoint saves it and the player can run the same
 * behaviours. Bodies are in a short notation that expandPresetBody turns back into XML.
 */

export interface AnimPresetDef {
  id: number
  cls: 'entr' | 'emph' | 'exit'
  sub: number
  /** Length of the effect as written (ms); 0 for an effect that just sets a state. */
  dur: number
  /** Timing attributes of the effect node, as PowerPoint orders them. */
  head: string
  /**
   * The text build the effect node declares; '' means it takes no build group either,
   * 'none' a build group without a text build.
   */
  iter: '' | 'pct' | 'abs' | 'none'
  body: string
  /** The wait between letters as the node declares it: thousandths of a percent of the effect, or ms. */
  step: number
}

const def = (
  id: number,
  cls: AnimPresetDef['cls'],
  sub: number,
  dur: number,
  head: string,
  iter: AnimPresetDef['iter'],
  body: string,
  step = 0,
): AnimPresetDef => ({ id, cls, sub, dur, head, iter, body, step })

/** The wait between the letters of a preset (ms), for an effect of length `durMs`. */
export const presetStepMs = (def: AnimPresetDef, durMs: number): number =>
  def.iter === 'pct' ? (def.step / 100000) * durMs : def.iter === 'abs' ? def.step : 0

const HOLD = 'fill="hold"'

export const ANIM_PRESETS = {
  blinds: def(
    3,
    'entr',
    10,
    500,
    HOLD,
    'pct',
    '{V+}<p:animEffect transition="in" filter="blinds(horizontal)"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>',
  ),
  checkerboard: def(
    5,
    'entr',
    10,
    500,
    HOLD,
    'pct',
    '{V+}<p:animEffect transition="in" filter="checkerboard(across)"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>',
  ),
  dissolveIn: def(
    9,
    'entr',
    0,
    500,
    HOLD,
    'pct',
    '{V+}<p:animEffect transition="in" filter="dissolve"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>',
  ),
  peekIn: def(
    12,
    'entr',
    4,
    500,
    HOLD,
    'pct',
    '{V+}{N+}<p:cTn dur="500"/>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|#ppt_y+#ppt_h*1.125000}{K|100000|#ppt_y}</p:tavLst></p:anim><p:animEffect transition="in" filter="wipe(up)"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>',
  ),
  randomBars: def(
    14,
    'entr',
    10,
    500,
    HOLD,
    'pct',
    '{V+}<p:animEffect transition="in" filter="randombar(horizontal)"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>',
  ),
  shapeIn: def(
    6,
    'entr',
    16,
    2000,
    HOLD,
    'pct',
    '{V+}<p:animEffect transition="in" filter="circle(in)"><p:cBhvr><p:cTn dur="2000"/>{T}</p:cBhvr></p:animEffect>',
  ),
  strips: def(
    18,
    'entr',
    12,
    500,
    HOLD,
    'pct',
    '{V+}<p:animEffect transition="in" filter="strips(downLeft)"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>',
  ),
  wedge: def(
    20,
    'entr',
    0,
    2000,
    HOLD,
    'pct',
    '{V+}<p:animEffect transition="in" filter="wedge"><p:cBhvr><p:cTn dur="2000"/>{T}</p:cBhvr></p:animEffect>',
  ),
  wheel: def(
    21,
    'entr',
    1,
    2000,
    HOLD,
    'pct',
    '{V+}<p:animEffect transition="in" filter="wheel(1)"><p:cBhvr><p:cTn dur="2000"/>{T}</p:cBhvr></p:animEffect>',
  ),
  expand: def(
    55,
    'entr',
    0,
    1000,
    HOLD,
    'pct',
    '{V+}{N}<p:cTn dur="1000" fill="hold"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|#ppt_w*0.70}{K|100000|#ppt_w}</p:tavLst></p:anim>{N}<p:cTn dur="1000" fill="hold"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|#ppt_h}{K|100000|#ppt_h}</p:tavLst></p:anim><p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="1000"/>{T}</p:cBhvr></p:animEffect>',
  ),
  swivel: def(
    45,
    'entr',
    0,
    2000,
    HOLD,
    'pct',
    '{V+}<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="2000"/>{T}</p:cBhvr></p:animEffect>{N}<p:cTn dur="2000" fill="hold"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{F|0|0|#ppt_w*sin(2.5*pi*$)}{F|100000|1}</p:tavLst></p:anim>{N}<p:cTn dur="2000" fill="hold"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|#ppt_h}{K|100000|#ppt_h}</p:tavLst></p:anim>',
  ),
  fadedZoom: def(
    53,
    'entr',
    16,
    500,
    HOLD,
    'pct',
    '{V+}{N}<p:cTn dur="500" fill="hold"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{F|0|0}{K|100000|#ppt_w}</p:tavLst></p:anim>{N}<p:cTn dur="500" fill="hold"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{F|0|0}{K|100000|#ppt_h}</p:tavLst></p:anim><p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>',
  ),
  centerRevolve: def(
    43,
    'entr',
    0,
    1000,
    HOLD,
    'pct',
    '{V+}<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="100"/>{T}</p:cBhvr></p:animEffect>{N}<p:cTn dur="400" fill="hold"/>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|#ppt_x}{K|100000|#ppt_x}</p:tavLst></p:anim>{N}<p:cTn dur="400" fill="hold"/>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|#ppt_y+0.31}{K|100000|#ppt_y+0.31}</p:tavLst></p:anim>{N}<p:cTn dur="600" decel="50000" fill="hold">{D|400}</p:cTn>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|#ppt_x}{K|5000|#ppt_x+0.0242}{K|10000|#ppt_x+0.0479}{K|15000|#ppt_x+0.0704}{K|20000|#ppt_x+0.0911}{K|25000|#ppt_x+0.1096}{K|30000|#ppt_x+0.1254}{K|35000|#ppt_x+0.1381}{K|40000|#ppt_x+0.1474}{K|45000|#ppt_x+0.1531}{K|50000|#ppt_x+0.1550}{K|55000|#ppt_x+0.1531}{K|60000|#ppt_x+0.1474}{K|65000|#ppt_x+0.1381}{K|70000|#ppt_x+0.1254}{K|75000|#ppt_x+0.1096}{K|80000|#ppt_x+0.0911}{K|85000|#ppt_x+0.0704}{K|90000|#ppt_x+0.0479}{K|95000|#ppt_x+0.0242}{K|100000|#ppt_x}</p:tavLst></p:anim>{N}<p:cTn dur="600" decel="50000" fill="hold">{D|400}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|#ppt_y+0.31}{K|5000|#ppt_y+0.308}{K|10000|#ppt_y+0.3024}{K|15000|#ppt_y+0.2931}{K|20000|#ppt_y+0.2804}{K|25000|#ppt_y+0.2646}{K|30000|#ppt_y+0.2461}{K|35000|#ppt_y+0.2253}{K|40000|#ppt_y+0.2029}{K|45000|#ppt_y+0.1792}{K|50000|#ppt_y+0.155}{K|55000|#ppt_y+0.1307}{K|60000|#ppt_y+0.1071}{K|65000|#ppt_y+0.0846}{K|70000|#ppt_y+0.0639}{K|75000|#ppt_y+0.0454}{K|80000|#ppt_y+0.0296}{K|85000|#ppt_y+0.0169}{K|90000|#ppt_y+0.0076}{K|95000|#ppt_y+0.0019}{K|100000|#ppt_y}</p:tavLst></p:anim>',
  ),
  ascend: def(
    42,
    'entr',
    0,
    1000,
    HOLD,
    'pct',
    '{V+}<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="1000"/>{T}</p:cBhvr></p:animEffect>{N}<p:cTn dur="1000" fill="hold"/>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|#ppt_x}{K|100000|#ppt_x}</p:tavLst></p:anim>{N}<p:cTn dur="1000" fill="hold"/>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|#ppt_y+.1}{K|100000|#ppt_y}</p:tavLst></p:anim>',
  ),
  descend: def(
    47,
    'entr',
    0,
    1000,
    HOLD,
    'pct',
    '{V+}<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="1000"/>{T}</p:cBhvr></p:animEffect>{N}<p:cTn dur="1000" fill="hold"/>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|#ppt_x}{K|100000|#ppt_x}</p:tavLst></p:anim>{N}<p:cTn dur="1000" fill="hold"/>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|#ppt_y-.1}{K|100000|#ppt_y}</p:tavLst></p:anim>',
  ),
  growTurn: def(
    31,
    'entr',
    0,
    1000,
    HOLD,
    'pct',
    '{V+}{N}<p:cTn dur="1000" fill="hold"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{F|0|0}{K|100000|#ppt_w}</p:tavLst></p:anim>{N}<p:cTn dur="1000" fill="hold"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{F|0|0}{K|100000|#ppt_h}</p:tavLst></p:anim>{N}<p:cTn dur="1000" fill="hold"/>{T}{A|style.rotation}</p:cBhvr><p:tavLst>{F|0|90}{F|100000|0}</p:tavLst></p:anim><p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="1000"/>{T}</p:cBhvr></p:animEffect>',
  ),
  riseUp: def(
    37,
    'entr',
    0,
    1000,
    HOLD,
    'pct',
    '{V+}<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="1000"/>{T}</p:cBhvr></p:animEffect>{N}<p:cTn dur="1000" fill="hold"/>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|#ppt_x}{K|100000|#ppt_x}</p:tavLst></p:anim>{N}<p:cTn dur="900" decel="100000" fill="hold"/>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|#ppt_y+1}{K|100000|#ppt_y-.03}</p:tavLst></p:anim>{N}<p:cTn dur="100" accel="100000" fill="hold">{D|900}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|#ppt_y-.03}{K|100000|#ppt_y}</p:tavLst></p:anim>',
  ),
  spinner: def(
    49,
    'entr',
    0,
    500,
    'decel="100000" fill="hold"',
    'pct',
    '{V+}{N}<p:cTn dur="500" fill="hold"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{F|0|0}{K|100000|#ppt_w}</p:tavLst></p:anim>{N}<p:cTn dur="500" fill="hold"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{F|0|0}{K|100000|#ppt_h}</p:tavLst></p:anim>{N}<p:cTn dur="500" fill="hold"/>{T}{A|style.rotation}</p:cBhvr><p:tavLst>{F|0|360}{F|100000|0}</p:tavLst></p:anim><p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>',
  ),
  stretch: def(
    17,
    'entr',
    10,
    500,
    HOLD,
    'pct',
    '{V+}{N}<p:cTn dur="500" fill="hold"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{F|0|0}{K|100000|#ppt_w}</p:tavLst></p:anim>{N}<p:cTn dur="500" fill="hold"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|#ppt_h}{K|100000|#ppt_h}</p:tavLst></p:anim>',
  ),
  compress: def(
    50,
    'entr',
    0,
    1000,
    'decel="100000" fill="hold"',
    'pct',
    '{V+}{N}<p:cTn dur="1000" fill="hold"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|#ppt_w+.3}{K|100000|#ppt_w}</p:tavLst></p:anim>{N}<p:cTn dur="1000" fill="hold"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|#ppt_h}{K|100000|#ppt_h}</p:tavLst></p:anim><p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="1000"/>{T}</p:cBhvr></p:animEffect>',
  ),
  boomerang: def(
    25,
    'entr',
    0,
    1000,
    HOLD,
    'pct',
    '{V+}{N}<p:cTn dur="500" decel="50000" fill="hold">{D|0}</p:cTn>{T}{A|style.rotation}</p:cBhvr><p:tavLst>{F|0|-90}{F|100000|0}</p:tavLst></p:anim>{N}<p:cTn dur="500" decel="50000" fill="hold">{D|0}</p:cTn>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|#ppt_w}{K|100000|#ppt_w*.05}</p:tavLst></p:anim>{N}<p:cTn dur="500" accel="50000" fill="hold">{D|500}</p:cTn>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|#ppt_w*.05}{K|100000|#ppt_w}</p:tavLst></p:anim>{N}<p:cTn dur="1000" fill="hold"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|#ppt_h}{K|100000|#ppt_h}</p:tavLst></p:anim>{N}<p:cTn dur="500" decel="50000" fill="hold">{D|0}</p:cTn>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|#ppt_x+.4}{K|100000|#ppt_x}</p:tavLst></p:anim>{N}<p:cTn dur="500" decel="50000" fill="hold">{D|0}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|#ppt_y-.2}{K|100000|#ppt_y+.1}</p:tavLst></p:anim>{N}<p:cTn dur="500" accel="50000" fill="hold">{D|500}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|#ppt_y+.1}{K|100000|#ppt_y}</p:tavLst></p:anim><p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="1000" decel="50000">{D|0}</p:cTn>{T}</p:cBhvr></p:animEffect>',
  ),
  credits: def(
    28,
    'entr',
    0,
    15000,
    HOLD,
    'pct',
    '{V+}{N}<p:cTn dur="15000" fill="hold"/>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|#ppt_x}{K|100000|#ppt_x}</p:tavLst></p:anim>{N}<p:cTn dur="15000" fill="hold"/>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|#ppt_y+1}{K|100000|#ppt_y-1}</p:tavLst></p:anim>',
  ),
  curveUp: def(
    52,
    'entr',
    0,
    1000,
    HOLD,
    'pct',
    '{V+}<p:animScale><p:cBhvr><p:cTn dur="1000" decel="50000" fill="hold">{D|0}</p:cTn>{T}</p:cBhvr><p:from x="250000" y="250000"/><p:to x="100000" y="100000"/></p:animScale><p:animMotion origin="layout" path="M -0.46736 0.92887  C -0.37517 0.88508  -0.02552 0.75279  0.0908 0.66613  C  0.20747 0.57948  0.21649 0.50394  0.23177 0.40825  C 0.24705 0.31256  0.22118 0.15964   0.18264 0.09152  C 0.1441 0.02341  0.03802 0.0  0.0 0.0  " pathEditMode="relative" ptsTypes=""><p:cBhvr><p:cTn dur="1000" decel="50000" fill="hold">{D|0}</p:cTn>{T}{A|ppt_x|ppt_y}</p:cBhvr></p:animMotion><p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="1000"/>{T}</p:cBhvr></p:animEffect>',
  ),
  floatAcross: def(
    30,
    'entr',
    0,
    1000,
    HOLD,
    'pct',
    '{V+}<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="800" decel="100000"/>{T}</p:cBhvr></p:animEffect>{N}<p:cTn dur="800" decel="100000" fill="hold"/>{T}{A|style.rotation}</p:cBhvr><p:tavLst>{F|0|-90}{F|100000|0}</p:tavLst></p:anim>{N}<p:cTn dur="800" decel="100000" fill="hold"/>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|#ppt_x+0.4}{K|100000|#ppt_x-0.05}</p:tavLst></p:anim>{N}<p:cTn dur="800" decel="100000" fill="hold"/>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|#ppt_y-0.4}{K|100000|#ppt_y+0.1}</p:tavLst></p:anim>{N}<p:cTn dur="200" accel="100000" fill="hold">{D|800}</p:cTn>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|#ppt_x-0.05}{K|100000|#ppt_x}</p:tavLst></p:anim>{N}<p:cTn dur="200" accel="100000" fill="hold">{D|800}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|#ppt_y+0.1}{K|100000|#ppt_y}</p:tavLst></p:anim>',
  ),
  pinwheel: def(
    35,
    'entr',
    0,
    2000,
    HOLD,
    'pct',
    '{V+}<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="2000"/>{T}</p:cBhvr></p:animEffect>{N}<p:cTn dur="2000" fill="hold"/>{T}{A|style.rotation}</p:cBhvr><p:tavLst>{F|0|720}{F|100000|0}</p:tavLst></p:anim>{N}<p:cTn dur="2000" fill="hold"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{F|0|0}{K|100000|#ppt_h}</p:tavLst></p:anim>{N}<p:cTn dur="2000" fill="hold"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{F|0|0}{K|100000|#ppt_w}</p:tavLst></p:anim>',
  ),
  spiralIn: def(
    15,
    'entr',
    0,
    1000,
    HOLD,
    'pct',
    '{V+}{N}<p:cTn dur="1000" fill="hold"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{F|0|0}{K|100000|#ppt_w}</p:tavLst></p:anim>{N}<p:cTn dur="1000" fill="hold"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{F|0|0}{K|100000|#ppt_h}</p:tavLst></p:anim>{N}<p:cTn dur="1000" fill="hold"/>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{F|0|0|#ppt_x+(cos(-2*pi*(1-$))*-#ppt_x-sin(-2*pi*(1-$))*(1-#ppt_y))*(1-$)}{F|100000|1}</p:tavLst></p:anim>{N}<p:cTn dur="1000" fill="hold"/>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{F|0|0|#ppt_y+(sin(-2*pi*(1-$))*-#ppt_x+cos(-2*pi*(1-$))*(1-#ppt_y))*(1-$)}{F|100000|1}</p:tavLst></p:anim>',
  ),
  basicSwivel: def(
    19,
    'entr',
    10,
    5000,
    HOLD,
    'pct',
    '{V+}{N}<p:cTn dur="5000" fill="hold"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{F|0|0|#ppt_w*sin(2.5*pi*$)}{F|100000|1}</p:tavLst></p:anim>{N}<p:cTn dur="5000" fill="hold"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|#ppt_h}{K|100000|#ppt_h}</p:tavLst></p:anim>',
  ),
  drop: def(
    38,
    'entr',
    0,
    1000,
    'accel="50000" fill="hold"',
    'pct',
    '{V+}<p:set><p:cBhvr><p:cTn dur="455" fill="hold">{D|0}</p:cTn>{T}{A|style.rotation}</p:cBhvr><p:to><p:strVal val="-45.0"/></p:to></p:set>{N}<p:cTn dur="455" fill="hold">{D|455}</p:cTn>{T}{A|style.rotation}</p:cBhvr><p:tavLst>{F|0|-45}{F|69900|45}{F|100000|0}</p:tavLst></p:anim>{N}<p:cTn dur="455" fill="hold">{D|0}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|#ppt_y-1}{K|100000|#ppt_y-(0.354*#ppt_w-0.172*#ppt_h)}</p:tavLst></p:anim>{N}<p:cTn dur="156" decel="50000" autoRev="1" fill="hold">{D|455}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|#ppt_y-(0.354*#ppt_w-0.172*#ppt_h)}{K|100000|#ppt_y-(0.354*#ppt_w-0.172*#ppt_h)-#ppt_h/2}</p:tavLst></p:anim>{N}<p:cTn dur="136" fill="hold">{D|864}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|#ppt_y-(0.354*#ppt_w-0.172*#ppt_h)}{K|100000|#ppt_y}</p:tavLst></p:anim>',
    50000,
  ),
  flip: def(
    56,
    'entr',
    0,
    1000,
    HOLD,
    'pct',
    '{V+}<p:anim by="(-#ppt_w*2)" calcmode="lin" valueType="num"><p:cBhvr rctx="PPT"><p:cTn dur="500" autoRev="1" fill="hold">{D|0}</p:cTn>{T}{A|ppt_w}</p:cBhvr></p:anim><p:anim by="(#ppt_w*0.50)" calcmode="lin" valueType="num"><p:cBhvr><p:cTn dur="500" decel="50000" autoRev="1" fill="hold">{D|0}</p:cTn>{T}{A|ppt_x}</p:cBhvr></p:anim><p:anim from="(-#ppt_h/2)" to="(#ppt_y)" calcmode="lin" valueType="num"><p:cBhvr><p:cTn dur="1000" fill="hold">{D|0}</p:cTn>{T}{A|ppt_y}</p:cBhvr></p:anim><p:animRot by="21600000"><p:cBhvr><p:cTn dur="1000" fill="hold">{D|0}</p:cTn>{T}{A|r}</p:cBhvr></p:animRot>',
    10000,
  ),
  whip: def(
    41,
    'entr',
    0,
    500,
    HOLD,
    'pct',
    '{V+}{N}<p:cTn dur="500" fill="hold"/>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|#ppt_x}{K|50000|#ppt_x+.1}{K|100000|#ppt_x}</p:tavLst></p:anim>{N}<p:cTn dur="500" fill="hold"/>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|#ppt_y}{K|100000|#ppt_y}</p:tavLst></p:anim>{N}<p:cTn dur="500" fill="hold"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|#ppt_h/10}{K|50000|#ppt_h+.01}{K|100000|#ppt_h}</p:tavLst></p:anim>{N}<p:cTn dur="500" fill="hold"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|#ppt_w/10}{K|50000|#ppt_w+.01}{K|100000|#ppt_w}</p:tavLst></p:anim><p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="500" tmFilter="0,0; .5, 1; 1, 1"/>{T}</p:cBhvr></p:animEffect>',
    10000,
  ),
  fillColor: def(
    1,
    'emph',
    2,
    2000,
    HOLD,
    '',
    '<p:animClr clrSpc="rgb" dir="cw"><p:cBhvr><p:cTn dur="2000" fill="hold"/>{T}{A|fillcolor}</p:cBhvr><p:to><a:schemeClr val="accent2"/></p:to></p:animClr><p:set><p:cBhvr><p:cTn dur="2000" fill="hold"/>{T}{A|fill.type}</p:cBhvr><p:to><p:strVal val="solid"/></p:to></p:set><p:set><p:cBhvr><p:cTn dur="2000" fill="hold"/>{T}{A|fill.on}</p:cBhvr><p:to><p:strVal val="true"/></p:to></p:set>',
  ),
  lineColor: def(
    7,
    'emph',
    2,
    2000,
    HOLD,
    '',
    '<p:animClr clrSpc="rgb" dir="cw"><p:cBhvr><p:cTn dur="2000" fill="hold"/>{T}{A|stroke.color}</p:cBhvr><p:to><a:schemeClr val="accent2"/></p:to></p:animClr><p:set><p:cBhvr><p:cTn dur="2000" fill="hold"/>{T}{A|stroke.on}</p:cBhvr><p:to><p:strVal val="true"/></p:to></p:set>',
  ),
  transparency: def(
    9,
    'emph',
    0,
    0,
    '',
    'abs',
    '<p:set><p:cBhvr><p:cTn dur="indefinite"/>{T}{A|style.opacity}</p:cBhvr><p:to><p:strVal val="0.5"/></p:to></p:set><p:animEffect filter="image" prLst="opacity: 0.5"><p:cBhvr rctx="IE"><p:cTn dur="indefinite"/>{T}</p:cBhvr></p:animEffect>',
  ),
  complementaryColor: def(
    21,
    'emph',
    0,
    500,
    HOLD,
    'pct',
    '<p:animClr clrSpc="hsl" dir="cw"><p:cBhvr override="childStyle"><p:cTn dur="500" fill="hold"/>{T}{A|style.color}</p:cBhvr><p:by><p:hsl h="7200000" s="0" l="0"/></p:by></p:animClr><p:animClr clrSpc="hsl" dir="cw"><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fillcolor}</p:cBhvr><p:by><p:hsl h="7200000" s="0" l="0"/></p:by></p:animClr><p:animClr clrSpc="hsl" dir="cw"><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|stroke.color}</p:cBhvr><p:by><p:hsl h="7200000" s="0" l="0"/></p:by></p:animClr><p:set><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fill.type}</p:cBhvr><p:to><p:strVal val="solid"/></p:to></p:set>',
  ),
  complementaryColor2: def(
    22,
    'emph',
    0,
    500,
    HOLD,
    'pct',
    '<p:animClr clrSpc="hsl" dir="cw"><p:cBhvr override="childStyle"><p:cTn dur="500" fill="hold"/>{T}{A|style.color}</p:cBhvr><p:by><p:hsl h="-7200000" s="0" l="0"/></p:by></p:animClr><p:animClr clrSpc="hsl" dir="cw"><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fillcolor}</p:cBhvr><p:by><p:hsl h="-7200000" s="0" l="0"/></p:by></p:animClr><p:animClr clrSpc="hsl" dir="cw"><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|stroke.color}</p:cBhvr><p:by><p:hsl h="-7200000" s="0" l="0"/></p:by></p:animClr><p:set><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fill.type}</p:cBhvr><p:to><p:strVal val="solid"/></p:to></p:set>',
  ),
  contrastingColor: def(
    23,
    'emph',
    0,
    500,
    HOLD,
    'pct',
    '<p:animClr clrSpc="hsl" dir="cw"><p:cBhvr override="childStyle"><p:cTn dur="500" fill="hold"/>{T}{A|style.color}</p:cBhvr><p:by><p:hsl h="10842353" s="0" l="0"/></p:by></p:animClr><p:animClr clrSpc="hsl" dir="cw"><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fillcolor}</p:cBhvr><p:by><p:hsl h="10842353" s="0" l="0"/></p:by></p:animClr><p:animClr clrSpc="hsl" dir="cw"><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|stroke.color}</p:cBhvr><p:by><p:hsl h="10842353" s="0" l="0"/></p:by></p:animClr><p:set><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fill.type}</p:cBhvr><p:to><p:strVal val="solid"/></p:to></p:set>',
  ),
  darken: def(
    24,
    'emph',
    0,
    500,
    HOLD,
    'pct',
    '<p:animClr clrSpc="hsl" dir="cw"><p:cBhvr override="childStyle"><p:cTn dur="500" fill="hold"/>{T}{A|style.color}</p:cBhvr><p:by><p:hsl h="0" s="-12549" l="-25098"/></p:by></p:animClr><p:animClr clrSpc="hsl" dir="cw"><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fillcolor}</p:cBhvr><p:by><p:hsl h="0" s="-12549" l="-25098"/></p:by></p:animClr><p:animClr clrSpc="hsl" dir="cw"><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|stroke.color}</p:cBhvr><p:by><p:hsl h="0" s="-12549" l="-25098"/></p:by></p:animClr><p:set><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fill.type}</p:cBhvr><p:to><p:strVal val="solid"/></p:to></p:set>',
  ),
  desaturate: def(
    25,
    'emph',
    0,
    500,
    HOLD,
    'pct',
    '<p:animClr clrSpc="hsl" dir="cw"><p:cBhvr override="childStyle"><p:cTn dur="500" fill="hold"/>{T}{A|style.color}</p:cBhvr><p:by><p:hsl h="0" s="-70588" l="0"/></p:by></p:animClr><p:animClr clrSpc="hsl" dir="cw"><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fillcolor}</p:cBhvr><p:by><p:hsl h="0" s="-70588" l="0"/></p:by></p:animClr><p:animClr clrSpc="hsl" dir="cw"><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|stroke.color}</p:cBhvr><p:by><p:hsl h="0" s="-70588" l="0"/></p:by></p:animClr><p:set><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fill.type}</p:cBhvr><p:to><p:strVal val="solid"/></p:to></p:set>',
  ),
  lighten: def(
    30,
    'emph',
    0,
    500,
    HOLD,
    'pct',
    '<p:animClr clrSpc="hsl" dir="cw"><p:cBhvr override="childStyle"><p:cTn dur="500" fill="hold"/>{T}{A|style.color}</p:cBhvr><p:by><p:hsl h="0" s="12549" l="25098"/></p:by></p:animClr><p:animClr clrSpc="hsl" dir="cw"><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fillcolor}</p:cBhvr><p:by><p:hsl h="0" s="12549" l="25098"/></p:by></p:animClr><p:animClr clrSpc="hsl" dir="cw"><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|stroke.color}</p:cBhvr><p:by><p:hsl h="0" s="12549" l="25098"/></p:by></p:animClr><p:set><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fill.type}</p:cBhvr><p:to><p:strVal val="solid"/></p:to></p:set>',
  ),
  objectColor: def(
    19,
    'emph',
    0,
    500,
    HOLD,
    'pct',
    '<p:animClr clrSpc="rgb" dir="cw"><p:cBhvr override="childStyle"><p:cTn dur="500" fill="hold"/>{T}{A|style.color}</p:cBhvr><p:to><a:schemeClr val="accent2"/></p:to></p:animClr><p:animClr clrSpc="rgb" dir="cw"><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fillcolor}</p:cBhvr><p:to><a:schemeClr val="accent2"/></p:to></p:animClr><p:set><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fill.type}</p:cBhvr><p:to><p:strVal val="solid"/></p:to></p:set><p:set><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fill.on}</p:cBhvr><p:to><p:strVal val="true"/></p:to></p:set>',
  ),
  colorPulse: def(
    27,
    'emph',
    0,
    500,
    'fill="remove"',
    'pct',
    '<p:animClr clrSpc="rgb" dir="cw"><p:cBhvr override="childStyle"><p:cTn dur="250" autoRev="1" fill="remove"/>{T}{A|style.color}</p:cBhvr><p:to><a:schemeClr val="bg1"/></p:to></p:animClr><p:animClr clrSpc="rgb" dir="cw"><p:cBhvr><p:cTn dur="250" autoRev="1" fill="remove"/>{T}{A|fillcolor}</p:cBhvr><p:to><a:schemeClr val="bg1"/></p:to></p:animClr><p:set><p:cBhvr><p:cTn dur="250" autoRev="1" fill="remove"/>{T}{A|fill.type}</p:cBhvr><p:to><p:strVal val="solid"/></p:to></p:set><p:set><p:cBhvr><p:cTn dur="250" autoRev="1" fill="remove"/>{T}{A|fill.on}</p:cBhvr><p:to><p:strVal val="true"/></p:to></p:set>',
  ),
  blink: def(
    35,
    'emph',
    0,
    1000,
    HOLD,
    'pct',
    '<p:anim calcmode="discrete" valueType="str"><p:cBhvr><p:cTn dur="1000" fill="hold"/>{T}{A|style.visibility}</p:cBhvr><p:tavLst>{K|0|hidden}{K|50000|visible}</p:tavLst></p:anim>',
  ),
  fontColor: def(
    3,
    'emph',
    2,
    2000,
    HOLD,
    'pct',
    '<p:animClr clrSpc="rgb" dir="cw"><p:cBhvr override="childStyle"><p:cTn dur="2000" fill="hold"/>{T}{A|style.color}</p:cBhvr><p:to><a:schemeClr val="accent2"/></p:to></p:animClr>',
  ),
  boldFlash: def(
    10,
    'emph',
    0,
    2000,
    HOLD,
    'pct',
    '<p:anim calcmode="discrete" valueType="str"><p:cBhvr override="childStyle"><p:cTn dur="2000" fill="hold"/>{T}{A|style.fontWeight}</p:cBhvr><p:tavLst>{K|0|normal}{K|50000|bold}{K|60000|normal}{K|100000|normal}</p:tavLst></p:anim>',
  ),
  brushColor: def(
    16,
    'emph',
    0,
    500,
    HOLD,
    'pct',
    '<p:set><p:cBhvr override="childStyle"><p:cTn dur="500" fill="hold"/>{T}{A|style.color}</p:cBhvr><p:to><p:clrVal><a:schemeClr val="accent2"/></p:clrVal></p:to></p:set><p:set><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fillcolor}</p:cBhvr><p:to><p:clrVal><a:schemeClr val="accent2"/></p:clrVal></p:to></p:set><p:set><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fill.type}</p:cBhvr><p:to><p:strVal val="solid"/></p:to></p:set>',
    4000,
  ),
  underline: def(
    18,
    'emph',
    0,
    500,
    HOLD,
    'pct',
    '<p:set><p:cBhvr override="childStyle"><p:cTn dur="500" fill="hold"/>{T}{A|style.textDecorationUnderline}</p:cBhvr><p:to><p:strVal val="true"/></p:to></p:set>',
    4000,
  ),
  growWithColor: def(
    28,
    'emph',
    0,
    500,
    HOLD,
    'pct',
    '<p:animClr clrSpc="rgb" dir="cw"><p:cBhvr override="childStyle"><p:cTn dur="500" fill="hold"/>{T}{A|style.color}</p:cBhvr><p:to><a:schemeClr val="accent2"/></p:to></p:animClr><p:animClr clrSpc="rgb" dir="cw"><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fillcolor}</p:cBhvr><p:to><a:schemeClr val="accent2"/></p:to></p:animClr><p:set><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}{A|fill.type}</p:cBhvr><p:to><p:strVal val="solid"/></p:to></p:set><p:anim to="1.5" calcmode="lin" valueType="num"><p:cBhvr override="childStyle"><p:cTn dur="500" fill="hold"/>{T}{A|style.fontSize}</p:cBhvr></p:anim>',
    10000,
  ),
  shimmer: def(
    36,
    'emph',
    0,
    500,
    HOLD,
    'pct',
    '<p:animScale><p:cBhvr><p:cTn dur="250" autoRev="1" fill="hold">{D|0}</p:cTn>{T}</p:cBhvr><p:to x="80000" y="100000"/></p:animScale><p:anim by="(#ppt_w*0.10)" calcmode="lin" valueType="num"><p:cBhvr><p:cTn dur="250" autoRev="1" fill="hold">{D|0}</p:cTn>{T}{A|ppt_x}</p:cBhvr></p:anim><p:anim by="(-#ppt_w*0.10)" calcmode="lin" valueType="num"><p:cBhvr><p:cTn dur="250" autoRev="1" fill="hold">{D|0}</p:cTn>{T}{A|ppt_y}</p:cBhvr></p:anim><p:animRot by="-480000"><p:cBhvr><p:cTn dur="250" autoRev="1" fill="hold">{D|0}</p:cTn>{T}{A|r}</p:cBhvr></p:animRot>',
    10000,
  ),
  boldReveal: def(
    15,
    'emph',
    0,
    0,
    '',
    'abs',
    '<p:set><p:cBhvr override="childStyle"><p:cTn dur="indefinite"/>{T}{A|style.fontWeight}</p:cBhvr><p:to><p:strVal val="bold"/></p:to></p:set>',
    25,
  ),
  wave: def(
    34,
    'emph',
    0,
    500,
    HOLD,
    'pct',
    '<p:animMotion origin="layout" path="M 0.0 0.0 L 0.0 -0.07213" pathEditMode="relative" ptsTypes=""><p:cBhvr><p:cTn dur="250" accel="50000" decel="50000" autoRev="1" fill="hold">{D|0}</p:cTn>{T}{A|ppt_x|ppt_y}</p:cBhvr></p:animMotion><p:animRot by="1500000"><p:cBhvr><p:cTn dur="125" fill="hold">{D|0}</p:cTn>{T}{A|r}</p:cBhvr></p:animRot><p:animRot by="-1500000"><p:cBhvr><p:cTn dur="125" fill="hold">{D|125}</p:cTn>{T}{A|r}</p:cBhvr></p:animRot><p:animRot by="-1500000"><p:cBhvr><p:cTn dur="125" fill="hold">{D|250}</p:cTn>{T}{A|r}</p:cBhvr></p:animRot><p:animRot by="1500000"><p:cBhvr><p:cTn dur="125" fill="hold">{D|375}</p:cTn>{T}{A|r}</p:cBhvr></p:animRot>',
    10000,
  ),
  blindsOut: def(
    3,
    'exit',
    10,
    500,
    HOLD,
    'pct',
    '<p:animEffect transition="out" filter="blinds(horizontal)"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>{V-|499}',
  ),
  checkerboardOut: def(
    5,
    'exit',
    10,
    500,
    HOLD,
    'pct',
    '<p:animEffect transition="out" filter="checkerboard(across)"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>{V-|499}',
  ),
  dissolveOut: def(
    9,
    'exit',
    0,
    500,
    HOLD,
    'pct',
    '<p:animEffect transition="out" filter="dissolve"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>{V-|499}',
  ),
  peekOut: def(
    12,
    'exit',
    4,
    500,
    HOLD,
    'pct',
    '{N+}<p:cTn dur="500"/>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|#ppt_y}{K|100000|#ppt_y+#ppt_h*1.125000}</p:tavLst></p:anim><p:animEffect transition="out" filter="wipe(down)"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>{V-|499}',
  ),
  randomBarsOut: def(
    14,
    'exit',
    10,
    500,
    HOLD,
    'pct',
    '<p:animEffect transition="out" filter="randombar(horizontal)"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>{V-|499}',
  ),
  shapeOut: def(
    6,
    'exit',
    32,
    2000,
    HOLD,
    'pct',
    '<p:animEffect transition="out" filter="circle(out)"><p:cBhvr><p:cTn dur="2000"/>{T}</p:cBhvr></p:animEffect>{V-|1999}',
  ),
  splitOut: def(
    16,
    'exit',
    21,
    500,
    HOLD,
    'pct',
    '<p:animEffect transition="out" filter="barn(inVertical)"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>{V-|499}',
  ),
  stripsOut: def(
    18,
    'exit',
    12,
    500,
    HOLD,
    'pct',
    '<p:animEffect transition="out" filter="strips(downLeft)"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>{V-|499}',
  ),
  wedgeOut: def(
    20,
    'exit',
    0,
    2000,
    HOLD,
    'pct',
    '<p:animEffect transition="out" filter="wedge"><p:cBhvr><p:cTn dur="2000"/>{T}</p:cBhvr></p:animEffect>{V-|1999}',
  ),
  wheelOut: def(
    21,
    'exit',
    1,
    2000,
    HOLD,
    'pct',
    '<p:animEffect transition="out" filter="wheel(1)"><p:cBhvr><p:cTn dur="2000"/>{T}</p:cBhvr></p:animEffect>{V-|1999}',
  ),
  contract: def(
    55,
    'exit',
    0,
    1000,
    HOLD,
    'pct',
    '{N}<p:cTn dur="1000"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|ppt_w}{K|100000|ppt_w*0.70}</p:tavLst></p:anim>{N}<p:cTn dur="1000"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|ppt_h}{K|100000|ppt_h}</p:tavLst></p:anim><p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn dur="1000"/>{T}</p:cBhvr></p:animEffect>{V-|999}',
  ),
  swivelOut: def(
    45,
    'exit',
    0,
    2000,
    HOLD,
    'pct',
    '<p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn dur="2000"/>{T}</p:cBhvr></p:animEffect>{N}<p:cTn dur="2000"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|ppt_w}{K|5000|0.92*ppt_w}{K|10000|0.71*ppt_w}{K|15000|0.38*ppt_w}{F|20000|0}{K|25000|-0.38*ppt_w}{K|30000|-0.71*ppt_w}{K|35000|-0.92*ppt_w}{K|40000|-ppt_w}{K|45000|-0.92*ppt_w}{K|50000|-0.71*ppt_w}{K|55000|-0.38*ppt_w}{F|60000|0}{K|65000|0.38*ppt_w}{K|70000|0.71*ppt_w}{K|75000|0.92*ppt_w}{K|80000|ppt_w}{K|85000|0.92*ppt_w}{K|90000|0.71*ppt_w}{K|95000|0.38*ppt_w}{F|100000|0}</p:tavLst></p:anim>{N}<p:cTn dur="2000"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|ppt_h}{K|100000|ppt_h}</p:tavLst></p:anim>{V-|1999}',
  ),
  fadedZoomOut: def(
    53,
    'exit',
    32,
    500,
    HOLD,
    'pct',
    '{N}<p:cTn dur="500"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|ppt_w}{F|100000|0}</p:tavLst></p:anim>{N}<p:cTn dur="500"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|ppt_h}{F|100000|0}</p:tavLst></p:anim><p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>{V-|499}',
  ),
  centerRevolveOut: def(
    43,
    'exit',
    0,
    1000,
    HOLD,
    'pct',
    '{N}<p:cTn dur="600" decel="50000">{D|0}</p:cTn>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|ppt_x}{K|5000|ppt_x+0.0242}{K|10000|ppt_x+0.0479}{K|15000|ppt_x+0.0704}{K|20000|ppt_x+0.0911}{K|25000|ppt_x+0.1096}{K|30000|ppt_x+0.1254}{K|35000|ppt_x+0.1381}{K|40000|ppt_x+0.1474}{K|45000|ppt_x+0.1531}{K|50000|ppt_x+0.155}{K|55000|ppt_x+0.1531}{K|60000|ppt_x+0.1474}{K|65000|ppt_x+0.1381}{K|70000|ppt_x+0.1254}{K|75000|ppt_x+0.1096}{K|80000|ppt_x+0.0911}{K|85000|ppt_x+0.0704}{K|90000|ppt_x+0.0479}{K|95000|ppt_x+0.0242}{K|100000|ppt_x}</p:tavLst></p:anim>{N}<p:cTn dur="400">{D|600}</p:cTn>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|ppt_x}{K|100000|ppt_x}</p:tavLst></p:anim>{N}<p:cTn dur="600" decel="50000">{D|0}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y}{K|5000|ppt_y+0.0019}{K|10000|ppt_y+0.0076}{K|15000|ppt_y+0.0169}{K|20000|ppt_y+0.0296}{K|25000|ppt_y+0.0454}{K|30000|ppt_y+0.0639}{K|35000|ppt_y+0.0846}{K|40000|ppt_y+0.1071}{K|45000|ppt_y+0.1307}{K|50000|ppt_y+0.155}{K|55000|ppt_y+0.1792}{K|60000|ppt_y+0.2029}{K|65000|ppt_y+0.2253}{K|70000|ppt_y+0.2461}{K|75000|ppt_y+0.2646}{K|80000|ppt_y+0.2804}{K|85000|ppt_y+0.2931}{K|90000|ppt_y+0.3024}{K|95000|ppt_y+0.308}{K|100000|ppt_y+0.31}</p:tavLst></p:anim>{N}<p:cTn dur="400">{D|600}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y}{K|100000|ppt_y}</p:tavLst></p:anim><p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn dur="100">{D|900}</p:cTn>{T}</p:cBhvr></p:animEffect>{V-|999}',
  ),
  collapse: def(
    17,
    'exit',
    10,
    500,
    HOLD,
    'pct',
    '{N}<p:cTn dur="500"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|ppt_w}{F|100000|0}</p:tavLst></p:anim>{N}<p:cTn dur="500"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|ppt_h}{K|100000|ppt_h}</p:tavLst></p:anim>{V-|499}',
  ),
  ascendOut: def(
    42,
    'exit',
    0,
    1000,
    HOLD,
    'pct',
    '<p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn dur="1000"/>{T}</p:cBhvr></p:animEffect>{N}<p:cTn dur="1000"/>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|ppt_x}{K|100000|ppt_x}</p:tavLst></p:anim>{N}<p:cTn dur="1000"/>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y}{K|100000|ppt_y+.1}</p:tavLst></p:anim>{V-|999}',
  ),
  descendOut: def(
    47,
    'exit',
    0,
    1000,
    HOLD,
    'pct',
    '<p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn dur="1000"/>{T}</p:cBhvr></p:animEffect>{N}<p:cTn dur="1000"/>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|ppt_x}{K|100000|ppt_x}</p:tavLst></p:anim>{N}<p:cTn dur="1000"/>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y}{K|100000|ppt_y-.1}</p:tavLst></p:anim>{V-|999}',
  ),
  shrinkTurn: def(
    31,
    'exit',
    0,
    1000,
    HOLD,
    'pct',
    '{N}<p:cTn dur="1000"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|ppt_w}{F|100000|0}</p:tavLst></p:anim>{N}<p:cTn dur="1000"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|ppt_h}{F|100000|0}</p:tavLst></p:anim>{N}<p:cTn dur="1000"/>{T}{A|style.rotation}</p:cBhvr><p:tavLst>{F|0|0}{F|100000|90}</p:tavLst></p:anim><p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn dur="1000"/>{T}</p:cBhvr></p:animEffect>{V-|999}',
  ),
  sinkDown: def(
    37,
    'exit',
    0,
    1000,
    HOLD,
    'pct',
    '<p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn dur="1000"/>{T}</p:cBhvr></p:animEffect>{N}<p:cTn dur="1000"/>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|ppt_x}{K|100000|ppt_x}</p:tavLst></p:anim>{N}<p:cTn dur="100" decel="100000"/>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y}{K|100000|ppt_y-.03}</p:tavLst></p:anim>{N}<p:cTn dur="900" accel="100000">{D|100}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y}{K|100000|ppt_y+1}</p:tavLst></p:anim>{V-|999}',
  ),
  spinnerOut: def(
    49,
    'exit',
    0,
    500,
    'accel="100000" fill="hold"',
    'pct',
    '{N}<p:cTn dur="500"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|ppt_w}{F|100000|0}</p:tavLst></p:anim>{N}<p:cTn dur="500"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|ppt_h}{F|100000|0}</p:tavLst></p:anim>{N}<p:cTn dur="500"/>{T}{A|style.rotation}</p:cBhvr><p:tavLst>{F|0|0}{F|100000|360}</p:tavLst></p:anim><p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>{V-|499}',
  ),
  stretchy: def(
    50,
    'exit',
    0,
    1000,
    'accel="100000" fill="hold"',
    'pct',
    '{N}<p:cTn dur="1000"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|ppt_w}{K|100000|ppt_w+.3}</p:tavLst></p:anim>{N}<p:cTn dur="1000"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|ppt_h}{K|100000|ppt_h}</p:tavLst></p:anim><p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn dur="1000"/>{T}</p:cBhvr></p:animEffect>{V-|999}',
  ),
  boomerangOut: def(
    25,
    'exit',
    0,
    1000,
    HOLD,
    'pct',
    '<p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn dur="1000" accel="50000">{D|0}</p:cTn>{T}</p:cBhvr></p:animEffect>{N}<p:cTn dur="500" accel="50000">{D|0}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y}{K|100000|ppt_y+.1}</p:tavLst></p:anim>{N}<p:cTn dur="500" decel="50000">{D|500}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y}{K|100000|ppt_y-.1}</p:tavLst></p:anim>{N}<p:cTn dur="500" accel="50000">{D|500}</p:cTn>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|ppt_x}{K|100000|ppt_x+.4}</p:tavLst></p:anim>{N}<p:cTn dur="1000"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|ppt_h}{K|100000|ppt_h}</p:tavLst></p:anim>{N}<p:cTn dur="500" accel="50000">{D|0}</p:cTn>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|ppt_w}{K|100000|ppt_w*.05}</p:tavLst></p:anim>{N}<p:cTn dur="500" decel="50000">{D|500}</p:cTn>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|ppt_w}{K|100000|ppt_w/.05}</p:tavLst></p:anim>{N}<p:cTn dur="500" accel="50000">{D|500}</p:cTn>{T}{A|style.rotation}</p:cBhvr><p:tavLst>{F|0|0}{F|100000|-90}</p:tavLst></p:anim>{V-|999}',
  ),
  bounceOut: def(
    26,
    'exit',
    0,
    2000,
    HOLD,
    'pct',
    '<p:animEffect transition="out" filter="wipe(down)"><p:cBhvr><p:cTn dur="180" accel="50000">{D|1820}</p:cTn>{T}</p:cBhvr></p:animEffect>{N}<p:cTn dur="1822" tmFilter="0,0; 0.14,0.31; 0.43,0.73; 0.71,0.91; 1.0,1.0">{D|0}</p:cTn>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|ppt_x}{K|100000|#ppt_x+0.25}</p:tavLst></p:anim>{N}<p:cTn dur="178">{D|1822}</p:cTn>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|ppt_x}{K|100000|ppt_x}</p:tavLst></p:anim>{N}<p:cTn dur="664" tmFilter="0.0,0.0;0.25,0.07;0.50,0.2;0.75,0.467;1.0,1.0">{D|0}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y}{K|5000|ppt_y+0.026}{K|10000|ppt_y+0.052}{K|15000|ppt_y+0.078}{K|20000|ppt_y+0.103}{K|30000|ppt_y+0.151}{K|40000|ppt_y+0.196}{K|50000|ppt_y+0.236}{K|60000|ppt_y+0.270}{K|70000|ppt_y+0.297}{K|80000|ppt_y+0.317}{K|90000|ppt_y+0.329}{K|100000|ppt_y+0.333}</p:tavLst></p:anim>{N}<p:cTn dur="664" tmFilter="0, 0; 0.125,0.2665; 0.25,0.4; 0.375,0.465; 0.5,0.5;  0.625,0.535; 0.75,0.6; 0.875,0.7335; 1,1">{D|664}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y}{K|10000|ppt_y-0.034}{K|20000|ppt_y-0.065}{K|30000|ppt_y-0.090}{K|40000|ppt_y-0.106}{K|50000|ppt_y-0.111}{K|60000|ppt_y-0.106}{K|70000|ppt_y-0.090}{K|80000|ppt_y-0.065}{K|90000|ppt_y-0.034}{K|100000|ppt_y}</p:tavLst></p:anim>{N}<p:cTn dur="332" tmFilter="0, 0; 0.125,0.2665; 0.25,0.4; 0.375,0.465; 0.5,0.5;  0.625,0.535; 0.75,0.6; 0.875,0.7335; 1,1">{D|1324}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y}{K|10000|ppt_y-0.011}{K|20000|ppt_y-0.022}{K|30000|ppt_y-0.030}{K|40000|ppt_y-0.035}{K|50000|ppt_y-0.037}{K|60000|ppt_y-0.035}{K|70000|ppt_y-0.030}{K|80000|ppt_y-0.022}{K|90000|ppt_y-0.011}{K|100000|ppt_y}</p:tavLst></p:anim>{N}<p:cTn dur="164" tmFilter="0, 0; 0.125,0.2665; 0.25,0.4; 0.375,0.465; 0.5,0.5;  0.625,0.535; 0.75,0.6; 0.875,0.7335; 1,1">{D|1656}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y}{K|10000|ppt_y-0.004}{K|20000|ppt_y-0.007}{K|30000|ppt_y-0.010}{K|40000|ppt_y-0.012}{K|50000|ppt_y-0.0123}{K|60000|ppt_y-0.012}{K|70000|ppt_y-0.010}{K|80000|ppt_y-0.007}{K|90000|ppt_y-0.004}{K|100000|ppt_y}</p:tavLst></p:anim>{N}<p:cTn dur="180" accel="50000">{D|1820}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y}{K|100000|ppt_y+ppt_h}</p:tavLst></p:anim><p:animScale><p:cBhvr><p:cTn dur="26">{D|620}</p:cTn>{T}</p:cBhvr><p:to x="100000" y="60000"/></p:animScale><p:animScale><p:cBhvr><p:cTn dur="166" decel="50000">{D|646}</p:cTn>{T}</p:cBhvr><p:to x="100000" y="100000"/></p:animScale><p:animScale><p:cBhvr><p:cTn dur="26">{D|1312}</p:cTn>{T}</p:cBhvr><p:to x="100000" y="80000"/></p:animScale><p:animScale><p:cBhvr><p:cTn dur="166" decel="50000">{D|1338}</p:cTn>{T}</p:cBhvr><p:to x="100000" y="100000"/></p:animScale><p:animScale><p:cBhvr><p:cTn dur="26">{D|1642}</p:cTn>{T}</p:cBhvr><p:to x="100000" y="90000"/></p:animScale><p:animScale><p:cBhvr><p:cTn dur="166" decel="50000">{D|1668}</p:cTn>{T}</p:cBhvr><p:to x="100000" y="100000"/></p:animScale><p:animScale><p:cBhvr><p:cTn dur="26">{D|1808}</p:cTn>{T}</p:cBhvr><p:to x="100000" y="95000"/></p:animScale><p:animScale><p:cBhvr><p:cTn dur="166" decel="50000">{D|1834}</p:cTn>{T}</p:cBhvr><p:to x="100000" y="100000"/></p:animScale>{V-|1999}',
  ),
  creditsOut: def(
    28,
    'exit',
    0,
    15000,
    HOLD,
    'pct',
    '{N}<p:cTn dur="15000"/>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|ppt_x}{K|100000|ppt_x}</p:tavLst></p:anim>{N}<p:cTn dur="15000"/>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y-1}{K|100000|ppt_y+1}</p:tavLst></p:anim>{V-|14999}',
  ),
  curveDown: def(
    52,
    'exit',
    0,
    1000,
    HOLD,
    'pct',
    '<p:animScale><p:cBhvr><p:cTn dur="1000" accel="50000">{D|0}</p:cTn>{T}</p:cBhvr><p:from x="100000" y="100000"/><p:to x="250000" y="250000"/></p:animScale><p:animMotion origin="layout" path="M 0.0000 0.0000 C 0.03802 0.0 0.1441 0.02341 0.1826 0.0915 C 0.22118 0.15964 0.24705 0.31256 0.2318 0.4083 C 0.21649 0.50394 0.20747 0.57948 0.0908 0.6661 C -0.02552 0.75279 -0.37517 0.88508 -0.4674 0.9289" pathEditMode="relative" ptsTypes=""><p:cBhvr><p:cTn dur="1000" accel="50000">{D|0}</p:cTn>{T}{A|ppt_x|ppt_y}</p:cBhvr></p:animMotion><p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn dur="1000"/>{T}</p:cBhvr></p:animEffect>{V-|999}',
  ),
  floatAcrossOut: def(
    30,
    'exit',
    0,
    1000,
    HOLD,
    'pct',
    '<p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn dur="800" accel="100000">{D|200}</p:cTn>{T}</p:cBhvr></p:animEffect>{N}<p:cTn dur="800" accel="100000">{D|200}</p:cTn>{T}{A|style.rotation}</p:cBhvr><p:tavLst>{F|0|0}{F|100000|-90}</p:tavLst></p:anim>{N}<p:cTn dur="200" decel="100000"/>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|ppt_x}{K|100000|ppt_x-0.05}</p:tavLst></p:anim>{N}<p:cTn dur="200" decel="100000"/>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y}{K|100000|ppt_y+0.1}</p:tavLst></p:anim>{N}<p:cTn dur="800" accel="100000">{D|200}</p:cTn>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|ppt_x}{K|100000|ppt_x+0.4+0.05}</p:tavLst></p:anim>{N}<p:cTn dur="800" accel="100000">{D|200}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y}{K|100000|ppt_y-0.4-0.1}</p:tavLst></p:anim>{V-|999}',
  ),
  pinwheelOut: def(
    35,
    'exit',
    0,
    2000,
    HOLD,
    'pct',
    '<p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn dur="2000"/>{T}</p:cBhvr></p:animEffect>{N}<p:cTn dur="2000"/>{T}{A|style.rotation}</p:cBhvr><p:tavLst>{F|0|0}{F|100000|720}</p:tavLst></p:anim>{N}<p:cTn dur="2000"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|ppt_h}{F|100000|0}</p:tavLst></p:anim>{N}<p:cTn dur="2000"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|ppt_w}{F|100000|0}</p:tavLst></p:anim>{V-|1999}',
  ),
  spiralOut: def(
    15,
    'exit',
    0,
    1000,
    HOLD,
    'pct',
    '{N}<p:cTn dur="1000"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|ppt_w}{F|100000|0}</p:tavLst></p:anim>{N}<p:cTn dur="1000"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|ppt_h}{F|100000|0}</p:tavLst></p:anim>{N}<p:cTn dur="1000"/>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|ppt_x}{K|5000|ppt_x+-0.0500*(ppt_x*0.9511+(1-ppt_y)*0.3090)}{K|10000|ppt_x+-0.1000*(ppt_x*0.8090+(1-ppt_y)*0.5878)}{K|15000|ppt_x+-0.1500*(ppt_x*0.5878+(1-ppt_y)*0.8090)}{K|20000|ppt_x+-0.2000*(ppt_x*0.3090+(1-ppt_y)*0.9511)}{K|25000|ppt_x+-0.2500*(ppt_x*-0.0000+(1-ppt_y)*1.0000)}{K|30000|ppt_x+-0.3000*(ppt_x*-0.3090+(1-ppt_y)*0.9511)}{K|35000|ppt_x+-0.3500*(ppt_x*-0.5878+(1-ppt_y)*0.8090)}{K|40000|ppt_x+-0.4000*(ppt_x*-0.8090+(1-ppt_y)*0.5878)}{K|45000|ppt_x+-0.4500*(ppt_x*-0.9511+(1-ppt_y)*0.3090)}{K|50000|ppt_x+-0.5000*(ppt_x*-1.0000+(1-ppt_y)*-0.0000)}{K|55000|ppt_x+-0.5500*(ppt_x*-0.9511+(1-ppt_y)*-0.3090)}{K|60000|ppt_x+-0.6000*(ppt_x*-0.8090+(1-ppt_y)*-0.5878)}{K|65000|ppt_x+-0.6500*(ppt_x*-0.5878+(1-ppt_y)*-0.8090)}{K|70000|ppt_x+-0.7000*(ppt_x*-0.3090+(1-ppt_y)*-0.9511)}{K|75000|ppt_x+-0.7500*(ppt_x*0.0000+(1-ppt_y)*-1.0000)}{K|80000|ppt_x+-0.8000*(ppt_x*0.3090+(1-ppt_y)*-0.9511)}{K|85000|ppt_x+-0.8500*(ppt_x*0.5878+(1-ppt_y)*-0.8090)}{K|90000|ppt_x+-0.9000*(ppt_x*0.8090+(1-ppt_y)*-0.5878)}{K|95000|ppt_x+-0.9500*(ppt_x*0.9511+(1-ppt_y)*-0.3090)}{K|100000|ppt_x+-1.0000*(ppt_x*1.0000+(1-ppt_y)*0.0000)}</p:tavLst></p:anim>{N}<p:cTn dur="1000"/>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y}{K|5000|ppt_y+-0.0500*(ppt_x*0.3090-(1-ppt_y)*0.9511)}{K|10000|ppt_y+-0.1000*(ppt_x*0.5878-(1-ppt_y)*0.8090)}{K|15000|ppt_y+-0.1500*(ppt_x*0.8090-(1-ppt_y)*0.5878)}{K|20000|ppt_y+-0.2000*(ppt_x*0.9511-(1-ppt_y)*0.3090)}{K|25000|ppt_y+-0.2500*(ppt_x*1.0000-(1-ppt_y)*-0.0000)}{K|30000|ppt_y+-0.3000*(ppt_x*0.9511-(1-ppt_y)*-0.3090)}{K|35000|ppt_y+-0.3500*(ppt_x*0.8090-(1-ppt_y)*-0.5878)}{K|40000|ppt_y+-0.4000*(ppt_x*0.5878-(1-ppt_y)*-0.8090)}{K|45000|ppt_y+-0.4500*(ppt_x*0.3090-(1-ppt_y)*-0.9511)}{K|50000|ppt_y+-0.5000*(ppt_x*-0.0000-(1-ppt_y)*-1.0000)}{K|55000|ppt_y+-0.5500*(ppt_x*-0.3090-(1-ppt_y)*-0.9511)}{K|60000|ppt_y+-0.6000*(ppt_x*-0.5878-(1-ppt_y)*-0.8090)}{K|65000|ppt_y+-0.6500*(ppt_x*-0.8090-(1-ppt_y)*-0.5878)}{K|70000|ppt_y+-0.7000*(ppt_x*-0.9511-(1-ppt_y)*-0.3090)}{K|75000|ppt_y+-0.7500*(ppt_x*-1.0000-(1-ppt_y)*0.0000)}{K|80000|ppt_y+-0.8000*(ppt_x*-0.9511-(1-ppt_y)*0.3090)}{K|85000|ppt_y+-0.8500*(ppt_x*-0.8090-(1-ppt_y)*0.5878)}{K|90000|ppt_y+-0.9000*(ppt_x*-0.5878-(1-ppt_y)*0.8090)}{K|95000|ppt_y+-0.9500*(ppt_x*-0.3090-(1-ppt_y)*0.9511)}{K|100000|ppt_y+-1.0000*(ppt_x*0.0000-(1-ppt_y)*1.0000)}</p:tavLst></p:anim>{V-|999}',
  ),
  basicSwivelOut: def(
    19,
    'exit',
    10,
    5000,
    HOLD,
    'pct',
    '{N}<p:cTn dur="5000"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|ppt_h}{K|100000|ppt_h}</p:tavLst></p:anim>{N}<p:cTn dur="5000"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|ppt_w}{K|5000|0.92*ppt_w}{K|10000|0.71*ppt_w}{K|15000|0.38*ppt_w}{F|20000|0}{K|25000|-0.38*ppt_w}{K|30000|-0.71*ppt_w}{K|35000|-0.92*ppt_w}{K|40000|-ppt_w}{K|45000|-0.92*ppt_w}{K|50000|-0.71*ppt_w}{K|55000|-0.38*ppt_w}{F|60000|0}{K|65000|0.38*ppt_w}{K|70000|0.71*ppt_w}{K|75000|0.92*ppt_w}{K|80000|ppt_w}{K|85000|0.92*ppt_w}{K|90000|0.71*ppt_w}{K|95000|0.38*ppt_w}{F|100000|0}</p:tavLst></p:anim>{V-|4999}',
  ),
  dropOut: def(
    38,
    'exit',
    0,
    1000,
    'accel="50000" fill="hold"',
    'pct',
    '{N}<p:cTn dur="1000">{D|0}</p:cTn>{T}{A|style.rotation}</p:cBhvr><p:tavLst>{F|0|0}{F|100000|45}</p:tavLst></p:anim>{N}<p:cTn dur="1000">{D|0}</p:cTn>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y}{K|100000|ppt_y+1}</p:tavLst></p:anim>{V-|999}',
    50000,
  ),
  flipOut: def(
    56,
    'exit',
    0,
    1000,
    HOLD,
    'pct',
    '<p:anim from="(ppt_w)" to="(-ppt_w*2)" calcmode="lin" valueType="num"><p:cBhvr rctx="PPT"><p:cTn dur="500" autoRev="1">{D|0}</p:cTn>{T}{A|ppt_w}</p:cBhvr></p:anim><p:anim by="(ppt_w*0.50)" calcmode="lin" valueType="num"><p:cBhvr><p:cTn dur="500" decel="50000" autoRev="1">{D|0}</p:cTn>{T}{A|ppt_x}</p:cBhvr></p:anim><p:anim from="(ppt_y)" to="(1+ppt_h/2)" calcmode="lin" valueType="num"><p:cBhvr><p:cTn dur="1000">{D|0}</p:cTn>{T}{A|ppt_y}</p:cBhvr></p:anim><p:animRot by="21600000"><p:cBhvr><p:cTn dur="1000">{D|0}</p:cTn>{T}{A|r}</p:cBhvr></p:animRot>{V-|999}',
    10000,
  ),
  whipOut: def(
    41,
    'exit',
    0,
    500,
    HOLD,
    'pct',
    '{N}<p:cTn dur="500"/>{T}{A|ppt_x}</p:cBhvr><p:tavLst>{K|0|ppt_x}{K|50000|ppt_x+.1}{K|100000|ppt_x}</p:tavLst></p:anim>{N}<p:cTn dur="500"/>{T}{A|ppt_y}</p:cBhvr><p:tavLst>{K|0|ppt_y}{K|100000|ppt_y}</p:tavLst></p:anim>{N}<p:cTn dur="500"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{K|0|ppt_h}{K|50000|ppt_h+.01}{K|100000|ppt_h/10}</p:tavLst></p:anim>{N}<p:cTn dur="500"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|ppt_w}{K|50000|ppt_w+.01}{K|100000|ppt_w/10}</p:tavLst></p:anim><p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn dur="500" tmFilter="0,0; .5, 0; 1, 1"/>{T}</p:cBhvr></p:animEffect>{V-|499}',
    10000,
  ),
} as const satisfies Record<string, AnimPresetDef>

export type AnimPresetKind = keyof typeof ANIM_PRESETS

export const ANIM_PRESET_KINDS = Object.keys(ANIM_PRESETS) as AnimPresetKind[]

const tablePreset = (effect: string): AnimPresetDef | undefined =>
  Object.hasOwn(ANIM_PRESETS, effect)
    ? ANIM_PRESETS[effect as AnimPresetKind]
    : Object.hasOwn(HAND, effect) && HAND[effect as keyof typeof HAND].body
      ? HAND[effect as keyof typeof HAND]
      : undefined

export type AnimOptionSectionId =
  'direction' | 'shapes' | 'spokes' | 'zoom' | 'vanishingPoint' | 'amount'

/** One list of Effect Options: its choices in PowerPoint's order and the one an effect starts with. */
export interface AnimOptionSection {
  id: AnimOptionSectionId
  choices: readonly string[]
  def: string
}

type Picks = Partial<Record<AnimOptionSectionId, string>>

interface OptionSpec {
  /** What the effect writes with every option at its default */
  base: AnimPresetDef
  sections: readonly AnimOptionSection[]
  /** What the picked choices change of `base` */
  make: (pick: Picks, base: AnimPresetDef) => Partial<AnimPresetDef>
}

const section = (
  id: AnimOptionSectionId,
  choices: readonly string[],
  def = choices[0]!,
): AnimOptionSection => ({ id, choices, def })

const filterArg = (body: string, arg: string): string =>
  body.replace(/(filter="\w+)\(\w+\)"/, `$1(${arg})"`)

const SIDE_SUB: Record<string, number> = { top: 1, right: 2, bottom: 4, left: 8 }

/** Blinds, Random Bars: Horizontal, Vertical. */
const bars = (base: AnimPresetDef): OptionSpec => ({
  base,
  sections: [section('direction', ['horizontal', 'vertical'])],
  make: ({ direction }, b) =>
    direction === 'vertical' ? { sub: 5, body: filterArg(b.body, 'vertical') } : {},
})

const checker = (base: AnimPresetDef, other: 'down' | 'up'): OptionSpec => ({
  base,
  sections: [section('direction', ['across', other])],
  make: ({ direction }, b) =>
    direction === other ? { sub: 5, body: filterArg(b.body, 'down') } : {},
})

const SIDES = ['bottom', 'left', 'right', 'top'] as const
const AXIS: Record<string, 'x' | 'y'> = { bottom: 'y', top: 'y', left: 'x', right: 'x' }
const SIZE = { x: 'w', y: 'h' } as const
const AWAY: Record<string, string> = { bottom: '+', right: '+', top: '-', left: '-' }
// the wipe uncovers the content from the side that crosses its frame's edge first
const PEEK_IN_WIPE: Record<string, string> = {
  bottom: 'up',
  left: 'right',
  right: 'left',
  top: 'down',
}
const PEEK_OUT_WIPE: Record<string, string> = {
  bottom: 'down',
  left: 'left',
  right: 'right',
  top: 'up',
}

const peek = (base: AnimPresetDef): OptionSpec => ({
  base,
  sections: [section('direction', SIDES)],
  make: ({ direction: side = 'bottom' }) => {
    const a = AXIS[side]!
    const off = `#ppt_${a}${AWAY[side]}#ppt_${SIZE[a]}*1.125000`
    const move = (from: string, to: string): string =>
      `{N+}<p:cTn dur="500"/>{T}{A|ppt_${a}}</p:cBhvr><p:tavLst>{K|0|${from}}{K|100000|${to}}</p:tavLst></p:anim>`
    const wipe = (dir: string, arg: string): string =>
      `<p:animEffect transition="${dir}" filter="wipe(${arg})"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>`
    return {
      sub: SIDE_SUB[side]!,
      body:
        base.cls === 'entr'
          ? `{V+}${move(off, `#ppt_${a}`)}${wipe('in', PEEK_IN_WIPE[side]!)}`
          : `${move(`#ppt_${a}`, off)}${wipe('out', PEEK_OUT_WIPE[side]!)}{V-|499}`,
    }
  },
})

const SHAPE_ID: Record<string, number> = { circle: 6, box: 4, diamond: 8, plus: 13 }

const shape = (base: AnimPresetDef, dir: 'in' | 'out'): OptionSpec => ({
  base,
  sections: [
    section('direction', ['in', 'out'], dir),
    section('shapes', ['circle', 'box', 'diamond', 'plus']),
  ],
  make: ({ direction = dir, shapes = 'circle' }, b) => ({
    id: SHAPE_ID[shapes]!,
    sub: direction === 'in' ? 16 : 32,
    body: b.body.replace(/filter="\w+\(\w+\)"/, `filter="${shapes}(${direction})"`),
  }),
})

const SPLIT_SUB: Record<string, number> = {
  horizontalIn: 26,
  horizontalOut: 42,
  verticalIn: 21,
  verticalOut: 37,
}

const split = (base: AnimPresetDef): OptionSpec => ({
  base,
  sections: [
    section(
      'direction',
      ['horizontalIn', 'horizontalOut', 'verticalIn', 'verticalOut'],
      'verticalIn',
    ),
  ],
  make: ({ direction = 'verticalIn' }, b) => {
    const [, axis, way] = /^(horizontal|vertical)(In|Out)$/.exec(direction)!
    return {
      sub: SPLIT_SUB[direction]!,
      body: filterArg(b.body, `${way!.toLowerCase()}${axis![0]!.toUpperCase()}${axis!.slice(1)}`),
    }
  },
})

const STRIPS: Record<string, [number, string]> = {
  leftDown: [12, 'downLeft'],
  leftUp: [9, 'upLeft'],
  rightDown: [6, 'downRight'],
  rightUp: [3, 'upRight'],
}

const strips = (base: AnimPresetDef): OptionSpec => ({
  base,
  sections: [section('direction', Object.keys(STRIPS))],
  make: ({ direction = 'leftDown' }, b) => ({
    sub: STRIPS[direction]![0],
    body: filterArg(b.body, STRIPS[direction]![1]),
  }),
})

const wheel = (base: AnimPresetDef): OptionSpec => ({
  base,
  sections: [section('spokes', ['1', '2', '3', '4', '8'])],
  make: ({ spokes = '1' }, b) => ({ sub: Number(spokes), body: filterArg(b.body, spokes) }),
})

/** One `p:anim` of a size or a place, from one value to another. */
const span = (attr: string, from: string, to: string, hold: boolean): string => {
  const key = (tm: number, v: string): string =>
    /^-?[\d.]+$/.test(v) ? `{F|${tm}|${v}}` : `{K|${tm}|${v}}`
  return `{N}<p:cTn dur="500"${hold ? ' fill="hold"' : ''}/>{T}{A|ppt_${attr}}</p:cBhvr><p:tavLst>${key(0, from)}${key(100000, to)}</p:tavLst></p:anim>`
}

/** Stretch and Collapse: across the middle, or from / to one side. */
const stretch = (base: AnimPresetDef): OptionSpec => ({
  base,
  sections: [section('direction', ['across', ...SIDES])],
  make: ({ direction: side = 'across' }) => {
    if (side === 'across') return {}
    const enters = base.cls === 'entr'
    const v = (name: string): string => `${enters ? '#' : ''}ppt_${name}`
    const a = AXIS[side]!
    const edge = `${v(a)}${AWAY[side]}${v(SIZE[a])}/2`
    const anims = (['x', 'y', 'w', 'h'] as const).map((attr) => {
      const still = v(attr)
      const moving = attr === a ? edge : attr === SIZE[a] ? '0' : still
      return enters ? span(attr, moving, still, true) : span(attr, still, moving, false)
    })
    return {
      sub: SIDE_SUB[side]!,
      body: enters ? `{V+}${anims.join('')}` : `${anims.join('')}{V-|499}`,
    }
  },
})

/** PowerPoint's screen-bottom zoom: 8x for a target on up to 30% of the slide, down to 2x for a full slide. */
const BOTTOM_ZOOM = '(6*min(max({w}*{h},.3),1)-7.4)/-.7*'

/** Where a zoom starts (entrance) or ends (exit): a share of the size, and a place on the slide. */
const ZOOM_ENDS: Record<string, { size: string; at?: [string, string]; exitsInPlace?: boolean }> = {
  nothing: { size: '0' },
  center: { size: '0', at: ['0.5', '0.5'] },
  smaller: { size: '2/3*' },
  larger: { size: '4*' },
  bottom: { size: BOTTOM_ZOOM, at: ['0.5', `1+${BOTTOM_ZOOM}{h}/2`], exitsInPlace: true },
  slightlyLarger: { size: '4/3*' },
}

const zoomBody = (cls: AnimPresetDef['cls'], end: string, fade: boolean): string => {
  const enters = cls === 'entr'
  const v = (name: string): string => `${enters ? '#' : ''}ppt_${name}`
  const { size, at, exitsInPlace } = ZOOM_ENDS[end]!
  const filled = (f: string): string => f.replace(/\{([wh])\}/g, (_m, n: string) => v(n))
  const one = (attr: string, other: string): string =>
    enters ? span(attr, other, v(attr), true) : span(attr, v(attr), other, false)
  const sized = (attr: string): string =>
    one(attr, size === '0' ? '0' : `${filled(size)}${v(attr)}`)
  const placed = at
    ? (enters || !exitsInPlace ? one('x', at[0]) : '') + one('y', filled(at[1]))
    : ''
  const faded = fade
    ? `<p:animEffect transition="${enters ? 'in' : 'out'}" filter="fade"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>`
    : ''
  const body = sized('w') + sized('h') + faded + placed
  return enters ? `{V+}${body}` : `${body}{V-|499}`
}

/** Basic Zoom: PowerPoint's six ways, each a subtype of its own. */
const basicZoom = (base: AnimPresetDef): OptionSpec => {
  const enters = base.cls === 'entr'
  const ways: Record<string, [number, string]> = enters
    ? {
        in: [16, 'nothing'],
        inCenter: [528, 'center'],
        inSlightly: [272, 'smaller'],
        out: [32, 'larger'],
        outBottom: [36, 'bottom'],
        outSlightly: [288, 'slightlyLarger'],
      }
    : {
        out: [32, 'nothing'],
        outCenter: [544, 'center'],
        outSlightly: [288, 'smaller'],
        in: [16, 'larger'],
        inBottom: [20, 'bottom'],
        inSlightly: [272, 'slightlyLarger'],
      }
  return {
    base,
    sections: [section('zoom', Object.keys(ways))],
    make: ({ zoom }) =>
      zoom ? { sub: ways[zoom]![0], body: zoomBody(base.cls, ways[zoom]![1], false) } : {},
  }
}

/** Zoom: about the object's own centre, or from / to the centre of the slide. */
const fadedZoom = (base: AnimPresetDef): OptionSpec => ({
  base,
  sections: [section('vanishingPoint', ['objectCenter', 'slideCenter'])],
  make: ({ vanishingPoint }) =>
    vanishingPoint === 'slideCenter'
      ? { sub: base.cls === 'entr' ? 528 : 544, body: zoomBody(base.cls, 'center', true) }
      : {},
})

const GROW: Record<string, number> = { tiny: 25000, smaller: 50000, larger: 150000, huge: 400000 }
const SPIN: Record<string, number> = {
  quarter: 5400000,
  half: 10800000,
  full: 21600000,
  two: 43200000,
}

// effects outside the table whose options start from these; the ones with a body are written from it
const HAND = {
  splitIn: def(
    16,
    'entr',
    21,
    500,
    HOLD,
    'none',
    '{V+}<p:animEffect transition="in" filter="barn(inVertical)"><p:cBhvr><p:cTn dur="500"/>{T}</p:cBhvr></p:animEffect>',
  ),
  zoom: def(23, 'entr', 16, 500, HOLD, 'none', zoomBody('entr', 'nothing', false)),
  zoomOut: def(23, 'exit', 32, 500, HOLD, 'none', zoomBody('exit', 'nothing', false)),
  grow: def(6, 'emph', 0, 2000, HOLD, 'none', ''),
  spin: def(8, 'emph', 0, 2000, HOLD, 'none', ''),
}

const P = ANIM_PRESETS

const OPTION_SPECS: Record<string, OptionSpec> = {
  blinds: bars(P.blinds),
  blindsOut: bars(P.blindsOut),
  randomBars: bars(P.randomBars),
  randomBarsOut: bars(P.randomBarsOut),
  checkerboard: checker(P.checkerboard, 'down'),
  checkerboardOut: checker(P.checkerboardOut, 'up'),
  peekIn: peek(P.peekIn),
  peekOut: peek(P.peekOut),
  shapeIn: shape(P.shapeIn, 'in'),
  shapeOut: shape(P.shapeOut, 'out'),
  splitIn: split(HAND.splitIn),
  splitOut: split(P.splitOut),
  strips: strips(P.strips),
  stripsOut: strips(P.stripsOut),
  wheel: wheel(P.wheel),
  wheelOut: wheel(P.wheelOut),
  stretch: stretch(P.stretch),
  collapse: stretch(P.collapse),
  zoom: basicZoom(HAND.zoom),
  zoomOut: basicZoom(HAND.zoomOut),
  fadedZoom: fadedZoom(P.fadedZoom),
  fadedZoomOut: fadedZoom(P.fadedZoomOut),
  basicSwivel: {
    base: P.basicSwivel,
    sections: [section('direction', ['horizontal', 'vertical'])],
    make: ({ direction }) =>
      direction === 'vertical'
        ? {
            sub: 5,
            body: '{V+}{N}<p:cTn dur="5000" fill="hold"/>{T}{A|ppt_w}</p:cBhvr><p:tavLst>{K|0|#ppt_w}{K|100000|#ppt_w}</p:tavLst></p:anim>{N}<p:cTn dur="5000" fill="hold"/>{T}{A|ppt_h}</p:cBhvr><p:tavLst>{F|0|0|#ppt_h*sin(2.5*pi*$)}{F|100000|1}</p:tavLst></p:anim>',
          }
        : {},
  },
  basicSwivelOut: {
    base: P.basicSwivelOut,
    sections: [section('direction', ['horizontal', 'vertical'])],
    make: ({ direction }, b) =>
      direction === 'vertical'
        ? { sub: 5, body: b.body.replace(/ppt_[wh]/g, (m) => (m === 'ppt_w' ? 'ppt_h' : 'ppt_w')) }
        : {},
  },
  grow: {
    base: HAND.grow,
    sections: [
      section('direction', ['horizontal', 'vertical', 'both'], 'both'),
      section('amount', Object.keys(GROW), 'larger'),
    ],
    make: ({ direction = 'both', amount = 'larger' }) => {
      const by = GROW[amount]!
      const x = direction === 'vertical' ? 100000 : by
      const y = direction === 'horizontal' ? 100000 : by
      return {
        body: `<p:animScale><p:cBhvr><p:cTn dur="2000" fill="hold"/>{T}</p:cBhvr><p:by x="${x}" y="${y}"/></p:animScale>`,
      }
    },
  },
  spin: {
    base: HAND.spin,
    sections: [
      section('direction', ['clockwise', 'counterclockwise']),
      section('amount', Object.keys(SPIN), 'full'),
    ],
    make: ({ direction, amount = 'full' }) => ({
      body: `<p:animRot by="${direction === 'counterclockwise' ? '-' : ''}${SPIN[amount]}"><p:cBhvr><p:cTn dur="2000" fill="hold"/>{T}{A|r}</p:cBhvr></p:animRot>`,
    }),
  },
  transparency: {
    base: P.transparency,
    sections: [section('amount', ['25', '50', '75', '100'], '50')],
    make: ({ amount = '50' }, b) => ({
      body: b.body.replaceAll('0.5', String(1 - Number(amount) / 100)),
    }),
  },
}

/** The Effect Options an effect has beyond Sequence, in PowerPoint's order. */
export function animOptionSections(effect: string): readonly AnimOptionSection[] {
  return Object.hasOwn(OPTION_SPECS, effect) ? OPTION_SPECS[effect]!.sections : []
}

/** The choice each option section of an effect is on, for a variant as it is saved. */
export function animOptionPicks(effect: string, variant?: string): Record<string, string> {
  const picked = variant ? variant.split('+') : []
  return Object.fromEntries(
    animOptionSections(effect).map((s) => [
      s.id,
      picked.find((c) => s.choices.includes(c)) ?? s.def,
    ]),
  )
}

/** A variant as it is saved: the choices that are not their section's default; none when all are. */
export function animVariantOf(effect: string, picks: Record<string, string>): string | undefined {
  const own = animOptionSections(effect).flatMap((s) => {
    const c = picks[s.id]
    return c && c !== s.def && s.choices.includes(c) ? [c] : []
  })
  return own.length ? own.join('+') : undefined
}

const variantDefs = new Map<string, AnimPresetDef>()

/**
 * What an effect writes: PowerPoint's preset, with the Effect Options of `variant` when
 * it names any. Undefined for the effects animation.ts writes by hand, options at default.
 */
export function animPresetOf(effect: string, variant?: string): AnimPresetDef | undefined {
  const canon = variant && animVariantOf(effect, animOptionPicks(effect, variant))
  if (!canon) return tablePreset(effect)
  const key = `${effect}:${canon}`
  let made = variantDefs.get(key)
  if (!made) {
    const spec = OPTION_SPECS[effect]!
    made = { ...spec.base, ...spec.make(animOptionPicks(effect, canon), spec.base) }
    variantDefs.set(key, made)
  }
  return made
}

export interface AnimVariantRef {
  kind: string
  variant: string
  def: AnimPresetDef
}

let variantIndex: Map<string, AnimVariantRef[]> | undefined

/** Every effect with an option off its default, under the preset class and id it is written with. */
export function animVariantsById(cls: string, id: number): readonly AnimVariantRef[] {
  if (!variantIndex) {
    variantIndex = new Map()
    for (const [kind, spec] of Object.entries(OPTION_SPECS)) {
      const combos = spec.sections.reduce<Array<Record<string, string>>>(
        (all, s) => all.flatMap((picks) => s.choices.map((c) => ({ ...picks, [s.id]: c }))),
        [{}],
      )
      for (const picks of combos) {
        const variant = animVariantOf(kind, picks)
        if (!variant) continue
        const made = animPresetOf(kind, variant)!
        const key = `${made.cls}:${made.id}`
        variantIndex.set(key, [...(variantIndex.get(key) ?? []), { kind, variant, def: made }])
      }
    }
  }
  return variantIndex.get(`${cls}:${id}`) ?? []
}

const tav = (tm: string, val: string, tag: string, fmla?: string): string =>
  `<p:tav tm="${tm}"${fmla ? ` fmla="${fmla}"` : ''}><p:val><p:${tag} val="${val}"/></p:val></p:tav>`

const visibility = (delay: string, state: string): string =>
  `<p:set><p:cBhvr><p:cTn dur="1" fill="hold">{D|${delay}}</p:cTn>{T}{A|style.visibility}</p:cBhvr><p:to><p:strVal val="${state}"/></p:to></p:set>`

/** A preset body as XML, every behaviour aimed at `target` (a whole <p:tgtEl>). */
export function expandPresetBody(body: string, target: string): string {
  return body
    .replaceAll('{N+}', '<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base">')
    .replaceAll('{N}', '<p:anim calcmode="lin" valueType="num"><p:cBhvr>')
    .replace(/\{F\|(\d+)\|([^|}]*)(?:\|([^}]*))?\}/g, (_m, tm, val, fmla) =>
      tav(tm, val, 'fltVal', fmla),
    )
    .replace(/\{K\|(\d+)\|([^}]*)\}/g, (_m, tm, val) => tav(tm, val, 'strVal'))
    .replace(/\{V-\|(\d+)\}/g, (_m, delay) => visibility(delay, 'hidden'))
    .replaceAll('{V+}', visibility('0', 'visible'))
    .replace(/\{D\|(\d+)\}/g, '<p:stCondLst><p:cond delay="$1"/></p:stCondLst>')
    .replace(
      /\{A\|([^}]*)\}/g,
      (_m, names: string) =>
        `<p:attrNameLst>${names
          .split('|')
          .map((n) => `<p:attrName>${n}</p:attrName>`)
          .join('')}</p:attrNameLst>`,
    )
    .replaceAll('{T}', target)
}

export * from './anim-paths'
