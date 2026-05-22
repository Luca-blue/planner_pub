/**
 * 不規則動詞辞書 { 原形: [変化形, ...] }
 * 中学・高校レベルの不規則動詞を網羅
 */
const IRREGULAR_VERBS = {
  // A
  arise:      ['arises', 'arose', 'arisen', 'arising'],
  awake:      ['awakes', 'awoke', 'awoken', 'awaking'],

  // B
  be:         ['am', 'is', 'are', 'was', 'were', 'been', 'being'],
  bear:       ['bears', 'bore', 'born', 'borne', 'bearing'],
  beat:       ['beats', 'beat', 'beaten', 'beating'],
  become:     ['becomes', 'became', 'become', 'becoming'],
  begin:      ['begins', 'began', 'begun', 'beginning'],
  bend:       ['bends', 'bent', 'bending'],
  bind:       ['binds', 'bound', 'binding'],
  bite:       ['bites', 'bit', 'bitten', 'biting'],
  bleed:      ['bleeds', 'bled', 'bleeding'],
  blow:       ['blows', 'blew', 'blown', 'blowing'],
  break:      ['breaks', 'broke', 'broken', 'breaking'],
  breed:      ['breeds', 'bred', 'breeding'],
  bring:      ['brings', 'brought', 'bringing'],
  build:      ['builds', 'built', 'building'],
  burn:       ['burns', 'burned', 'burnt', 'burning'],
  burst:      ['bursts', 'burst', 'bursting'],
  buy:        ['buys', 'bought', 'buying'],

  // C
  catch:      ['catches', 'caught', 'catching'],
  choose:     ['chooses', 'chose', 'chosen', 'choosing'],
  come:       ['comes', 'came', 'come', 'coming'],
  cost:       ['costs', 'cost', 'costing'],
  creep:      ['creeps', 'crept', 'creeping'],
  cut:        ['cuts', 'cut', 'cutting'],

  // D
  deal:       ['deals', 'dealt', 'dealing'],
  dig:        ['digs', 'dug', 'digging'],
  do:         ['does', 'did', 'done', 'doing'],
  draw:       ['draws', 'drew', 'drawn', 'drawing'],
  dream:      ['dreams', 'dreamed', 'dreamt', 'dreaming'],
  drink:      ['drinks', 'drank', 'drunk', 'drinking'],
  drive:      ['drives', 'drove', 'driven', 'driving'],

  // E
  eat:        ['eats', 'ate', 'eaten', 'eating'],

  // F
  fall:       ['falls', 'fell', 'fallen', 'falling'],
  feed:       ['feeds', 'fed', 'feeding'],
  feel:       ['feels', 'felt', 'feeling'],
  fight:      ['fights', 'fought', 'fighting'],
  find:       ['finds', 'found', 'finding'],
  fly:        ['flies', 'flew', 'flown', 'flying'],
  forbid:     ['forbids', 'forbade', 'forbidden', 'forbidding'],
  forget:     ['forgets', 'forgot', 'forgotten', 'forgetting'],
  forgive:    ['forgives', 'forgave', 'forgiven', 'forgiving'],
  freeze:     ['freezes', 'froze', 'frozen', 'freezing'],

  // G
  get:        ['gets', 'got', 'gotten', 'getting'],
  give:       ['gives', 'gave', 'given', 'giving'],
  go:         ['goes', 'went', 'gone', 'going'],
  grow:       ['grows', 'grew', 'grown', 'growing'],

  // H
  hang:       ['hangs', 'hung', 'hanging'],
  have:       ['has', 'had', 'having'],
  hear:       ['hears', 'heard', 'hearing'],
  hide:       ['hides', 'hid', 'hidden', 'hiding'],
  hit:        ['hits', 'hit', 'hitting'],
  hold:       ['holds', 'held', 'holding'],
  hurt:       ['hurts', 'hurt', 'hurting'],

  // K
  keep:       ['keeps', 'kept', 'keeping'],
  kneel:      ['kneels', 'knelt', 'kneeling'],
  know:       ['knows', 'knew', 'known', 'knowing'],

  // L
  lay:        ['lays', 'laid', 'laying'],
  lead:       ['leads', 'led', 'leading'],
  lean:       ['leans', 'leaned', 'leant', 'leaning'],
  learn:      ['learns', 'learned', 'learnt', 'learning'],
  leave:      ['leaves', 'left', 'leaving'],
  lend:       ['lends', 'lent', 'lending'],
  let:        ['lets', 'let', 'letting'],
  lie:        ['lies', 'lay', 'lain', 'lying'],
  light:      ['lights', 'lit', 'lighted', 'lighting'],
  lose:       ['loses', 'lost', 'losing'],

  // M
  make:       ['makes', 'made', 'making'],
  mean:       ['means', 'meant', 'meaning'],
  meet:       ['meets', 'met', 'meeting'],
  mistake:    ['mistakes', 'mistook', 'mistaken', 'mistaking'],

  // P
  pay:        ['pays', 'paid', 'paying'],
  prove:      ['proves', 'proved', 'proven', 'proving'],
  put:        ['puts', 'put', 'putting'],

  // R
  read:       ['reads', 'read', 'reading'],
  ride:       ['rides', 'rode', 'ridden', 'riding'],
  ring:       ['rings', 'rang', 'rung', 'ringing'],
  rise:       ['rises', 'rose', 'risen', 'rising'],
  run:        ['runs', 'ran', 'run', 'running'],

  // S
  say:        ['says', 'said', 'saying'],
  see:        ['sees', 'saw', 'seen', 'seeing'],
  seek:       ['seeks', 'sought', 'seeking'],
  sell:       ['sells', 'sold', 'selling'],
  send:       ['sends', 'sent', 'sending'],
  set:        ['sets', 'set', 'setting'],
  shake:      ['shakes', 'shook', 'shaken', 'shaking'],
  shine:      ['shines', 'shone', 'shined', 'shining'],
  shoot:      ['shoots', 'shot', 'shooting'],
  show:       ['shows', 'showed', 'shown', 'showing'],
  shrink:     ['shrinks', 'shrank', 'shrunk', 'shrinking'],
  shut:       ['shuts', 'shut', 'shutting'],
  sing:       ['sings', 'sang', 'sung', 'singing'],
  sink:       ['sinks', 'sank', 'sunk', 'sinking'],
  sit:        ['sits', 'sat', 'sitting'],
  sleep:      ['sleeps', 'slept', 'sleeping'],
  slide:      ['slides', 'slid', 'sliding'],
  smell:      ['smells', 'smelled', 'smelt', 'smelling'],
  speak:      ['speaks', 'spoke', 'spoken', 'speaking'],
  speed:      ['speeds', 'sped', 'speeded', 'speeding'],
  spend:      ['spends', 'spent', 'spending'],
  spill:      ['spills', 'spilled', 'spilt', 'spilling'],
  spread:     ['spreads', 'spread', 'spreading'],
  spring:     ['springs', 'sprang', 'sprung', 'springing'],
  stand:      ['stands', 'stood', 'standing'],
  steal:      ['steals', 'stole', 'stolen', 'stealing'],
  stick:      ['sticks', 'stuck', 'sticking'],
  sting:      ['stings', 'stung', 'stinging'],
  stink:      ['stinks', 'stank', 'stunk', 'stinking'],
  strike:     ['strikes', 'struck', 'striking'],
  swear:      ['swears', 'swore', 'sworn', 'swearing'],
  sweep:      ['sweeps', 'swept', 'sweeping'],
  swim:       ['swims', 'swam', 'swum', 'swimming'],
  swing:      ['swings', 'swung', 'swinging'],

  // T
  take:       ['takes', 'took', 'taken', 'taking'],
  teach:      ['teaches', 'taught', 'teaching'],
  tear:       ['tears', 'tore', 'torn', 'tearing'],
  tell:       ['tells', 'told', 'telling'],
  think:      ['thinks', 'thought', 'thinking'],
  throw:      ['throws', 'threw', 'thrown', 'throwing'],

  // U
  understand: ['understands', 'understood', 'understanding'],

  // W
  wake:       ['wakes', 'woke', 'woken', 'waking'],
  wear:       ['wears', 'wore', 'worn', 'wearing'],
  weep:       ['weeps', 'wept', 'weeping'],
  win:        ['wins', 'won', 'winning'],
  wind:       ['winds', 'wound', 'winding'],
  withdraw:   ['withdraws', 'withdrew', 'withdrawn', 'withdrawing'],
  write:      ['writes', 'wrote', 'written', 'writing'],
};


// ── 以下は前回から変更なし ───────────────────────────────────────

function cleanTargetWord(targetWord) {
  return targetWord.replace(/\(.*?\)/g, '').trim();
}

function findTargetSpan(sentence, targetWord) {
  const base = cleanTargetWord(targetWord).toLowerCase();
  const esc  = base.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

  const forms = new Set([
    base,
    base + 's',
    base + 'es',
    base + 'd',
    base + 'ed',
    base + 'ing',
    base.slice(0, -1) + 'ied',
    base.slice(0, -1) + 'ies',
    base.slice(0, -1) + 'ed',
    base.slice(0, -1) + 'ing',
    ...(IRREGULAR_VERBS[base] ?? []),
  ]);

  const sorted = [...forms].sort((a, b) => b.length - a.length);

  for (const form of sorted) {
    const escapedForm = form.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(`\\b${escapedForm}\\b`, 'i');
    const match = regex.exec(sentence);
    if (match) {
      return { start: match.index, end: match.index + match[0].length };
    }
  }

  return null;
}

function bracketTarget(entry, exampleIndex = 0) {
  const sentence = entry.example[exampleIndex];
  const span = findTargetSpan(sentence, entry.target_word);
  if (!span) return sentence;
  const { start, end } = span;
  return `${sentence.slice(0, start)}[${sentence.slice(start, end)}]${sentence.slice(end)}`;
}

function blankTarget(entry, exampleIndex = 0) {
  const sentence = entry.example[exampleIndex];
  const span = findTargetSpan(sentence, entry.target_word);
  if (!span) return sentence;
  const { start, end } = span;
  return `${sentence.slice(0, start)}_____${sentence.slice(end)}`;
}