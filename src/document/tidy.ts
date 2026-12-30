// What is wrong with the form of a text, whatever it says: found here in every paragraph, so that
// it doesn't depend on what a model overlooks. Only what is hardly ever meant is found.

/** What can be put right without knowing what the text is about. */
export const TIDY_KINDS = ['spaces', 'repeated', 'punctuation', 'slips'] as const;
export type TidyKind = (typeof TIDY_KINDS)[number];
export interface Flaw {
  kind: 'spaces' | 'repeated' | 'punctuation' | 'slip' | 'open' | 'blank';
  /** The words it is about, or what is to be there instead: teh → the. */
  words: string;
}
/** Something that can be put right: where it is, and what comes there. */
interface Slip {
  kind: 'spaces' | 'repeated' | 'punctuation' | 'slip';
  from: number;
  to: number;
  now: string;
  words: string;
}

const HAN = '\\u3400-\\u4dbf\\u4e00-\\u9fff';
const isHan = (one = '') => /[\u3400-\u4dbf\u4e00-\u9fff]/.test(one);
export const hanShare = (text: string) =>
  (text.match(/[\u3400-\u4dbf\u4e00-\u9fff]/g)?.length ?? 0) /
  Math.max(1, text.replace(/\s/g, '').length);
const every = (text: string, regex: RegExp) =>
  [...text.matchAll(regex)].map((match) => ({ match, at: match.index }));

/** Words that may well come twice. */
const MAY_REPEAT =
  /^(?:had|that|very|really|so|no|bye|ha|he|long|many|much|far|yes|well|now|there|blah|bla|knock|tut|win|cha)$/i;
/** 的的, but not 目的的 or 的的确: what may stand before and after a character that comes twice. */
const HAN_TWICE: Record<string, [before: string, after: string]> = {
  的: ['目', '确士'],
  了: ['', '解然断结事却案望'],
  是: ['', '非'],
  在: ['现存实所内潜正外', ''],
  和: ['共平温缓饱总柔调', '气平美谐解睦好'],
  与: ['参给赋授', '会'],
};
const PHRASE_TWICE = new RegExp(
  '(我们|你们|他们|它们|以及|进行|并且|因为|所以|可以|已经|如果|但是|或者|通过|根据|目前|公司|用户|客户|项目|产品|需要|没有|这个|那个|一个)\\1',
  'g',
);
/** Two words in a row that nobody means: “the invoice the invoice”, but not “more and more and”. */
const PAIR_TWICE =
  /^(?:the|a|an|this|these|those|our|your|their|his|her|its|my|of|in|for|with|from|at) (?!(?:and|or|by|after)$)\p{Ll}+$/iu;
/** Several words or characters that come twice in a row. */
function phrases(text: string): Slip[] {
  const kind = 'repeated' as const;
  const word = "[\\p{L}\\p{N}'’-]";
  const latin = new RegExp(
    `(^|[^\\p{L}\\p{N}'’-])((?:${word}+ ){1,9}${word}+) \\2(?!${word})`,
    'giu',
  );
  const words = every(text, latin).flatMap(({ match: [all, before, phrase], at }) => {
    const own = phrase.split(' ');
    // “Again and again and again” is meant, and so is a line of names.
    const isSlip =
      own.length > 2
        ? new Set(own.map((one) => one.toLowerCase())).size > 2 &&
          own.filter((one) => /^\p{Ll}{2,}$/u.test(one)).length > 1
        : PAIR_TWICE.test(phrase);
    const from = at + before.length + phrase.length;
    return isSlip
      ? [{ kind, from, to: at + all.length, now: '', words: all.slice(before.length) }]
      : [];
  });
  const han = every(text, /([\u4e00-\u9fff]{4,24}?)\1/g).flatMap(({ match: [two, one], at }) =>
    // 哈哈哈哈
    /^(.+?)\1+$/.test(one)
      ? []
      : [{ kind, from: at + one.length, to: at + two.length, now: '', words: two }],
  );
  return [...words, ...han];
}
function repeated(text: string): Slip[] {
  const latin = /(^|[^\p{L}\p{N}'’-])(\p{L}+)([ \u00a0]+)(\2)(?![\p{L}\p{N}'’-])/giu;
  const words = every(text, latin).flatMap(({ match: [all, before, one, space, other], at }) => {
    // “Baden Baden” is a name.
    const isMeant = MAY_REPEAT.test(one) || /^\p{Lu}/u.test(other) || isHan(one);
    const from = at + before.length + one.length;
    const slip = { from, to: at + all.length, now: '', words: `${one} ${other}` };
    return isMeant
      ? []
      : [{ kind: 'repeated' as const, ...slip, to: from + space.length + other.length }];
  });
  const characters = every(text, /([的了是在和与])\1/g).flatMap(({ match: [two, one], at }) => {
    const [before, after] = HAN_TWICE[one];
    const isMeant =
      (at > 0 && before.includes(text[at - 1])) || after.includes(text[at + 2] ?? '\n');
    return isMeant
      ? []
      : [{ kind: 'repeated' as const, from: at, to: at + 2, now: one, words: two }];
  });
  const common = every(text, PHRASE_TWICE).map(({ match: [two, one], at }) => ({
    ...{ kind: 'repeated' as const, from: at, to: at + two.length, now: one, words: two },
  }));
  return [...words, ...characters, ...common, ...phrases(text)];
}

const FULL: Record<string, string> = {
  ...{ ',': '，', ';': '；', ':': '：', '?': '？', '!': '！', '.': '。' },
};
function punctuation(text: string): Slip[] {
  const kind = 'punctuation' as const;
  const twice = every(text, /([，；：、,;])\1+|(?:。。)(?!。)/g)
    .filter(({ at }) => text[at - 1] !== '。')
    .map(({ match: [all], at }) => ({
      ...{ kind, from: at, to: at + all.length, now: all[0], words: all },
    }));
  // An English sentence may quote Chinese words.
  if (hanShare(text) < 0.3) return twice;
  const [before, opening] = [`[${HAN}”’」』）】》]`, `[${HAN}“‘「『（(【《]`];
  const half = [
    new RegExp(`(${before})([,;:?!])( ?)(?![,;:?!.)\\]])`, 'g'),
    new RegExp(`(${before})(\\.)( ?)(?=${opening}|$)`, 'g'),
  ].flatMap((regex) =>
    every(text, regex).map(({ match: [all, one, sign], at }) => ({
      ...{ kind, from: at + one.length, to: at + all.length, now: FULL[sign] },
      words: one + sign,
    })),
  );
  const inside = new RegExp(`\\(([^()]*[${HAN}][^()]*)\\)`, 'g');
  const brackets = every(text, inside).flatMap(({ match: [all], at }) => [
    { kind, from: at, to: at + 1, now: '（', words: all },
    { kind, from: at + all.length - 1, to: at + all.length, now: '）', words: '' },
  ]);
  return [...half, ...twice, ...brackets];
}

/** Words that tell French, which has a space before some signs. */
const FRENCH = /\b(?:le|la|les|des|est|une|pour|dans|que|nous|vous)\b/gi;
/** A line with fewer characters may be lined up with spaces: 目  录. */
const SHORT = 9;
function spaces(text: string): Slip[] {
  const kind = 'spaces' as const;
  if (!text.trim()) return [];
  const wordBefore = (at: number) => /[^\s]*$/.exec(text.slice(0, at))![0].slice(-20);
  const wordAfter = (at: number) => /^[^\s]*/.exec(text.slice(at))![0].slice(0, 20);
  const isLinedUp = text.trim().length < SHORT;
  const inner = isLinedUp
    ? []
    : every(text, /([^\s.!?:：。！？])( {2,3})(?=\S)/g).map(({ match: [, one, some], at }) => {
        const [from, to] = [at + one.length, at + one.length + some.length];
        const now = isHan(one) && isHan(text[to]) ? '' : ' ';
        return { kind, from, to, now, words: wordBefore(from) + some + wordAfter(to) };
      });
  const isFrench = (text.match(FRENCH)?.length ?? 0) > 1;
  const signs = every(
    text,
    isFrench ? /(\S)( +)([,.])(?=\s|$)/g : /(\S)( +)([,.;:!?])(?=\s|$)/g,
  ).map(({ match: [, one, some, sign], at }) => {
    const from = at + one.length;
    return { kind, from, to: from + some.length, now: '', words: wordBefore(from) + some + sign };
  });
  const full = every(text, /( +)([，。；：！？、）】》])|([，；、（【《])( +)(?=\S)/g).map(
    ({ match: [, some, , sign = '', more = ''], at }) => {
      const from = at + sign.length;
      const to = from + (some ?? more).length;
      return { kind, from, to, now: '', words: text.slice(Math.max(0, from - 1), to + 1) };
    },
  );
  // Names in a line have spaces between them, sentences don't.
  const between =
    isLinedUp || !/[，。；：]/.test(text)
      ? []
      : every(text, new RegExp(`([${HAN}])( )(?=[${HAN}])`, 'g')).map(({ at }) => ({
          ...{ kind, from: at + 1, to: at + 2, now: '', words: text.slice(at, at + 3) },
        }));
  const end = text.trimEnd().length;
  const last =
    end < text.length
      ? [{ kind, from: end, to: text.length, now: '', words: wordBefore(end) + ' ' }]
      : [];
  const all = [...inner, ...signs, ...full, ...between, ...last];
  return all.filter(
    (one, i) => !all.slice(0, i).some((other) => one.from < other.to && other.from < one.to),
  );
}

/** Slips of Chinese words that are hardly ever anything else. */
const HAN_SLIPS: [slip: RegExp, now: string][] = [
  [/登陆(?=系统|账号|帐号|网站|平台|后台|页面|邮箱|界面|密码|微信|官网)/g, '登录'],
  [/帐(?=号|户|单|目|本)/g, '账'],
  ...(
    [
      ...['既使 即使', '做为 作为', '按装 安装', '部份 部分', '身分证 身份证', '因该 应该'],
      ...['以经 已经', '在次 再次', '必需要 必须要', '即然 既然', '甚致 甚至', '座落 坐落'],
      ...['幅射 辐射', '松驰 松弛', '渡假 度假', '布署 部署', '复盖 覆盖', '报消 报销'],
      ...['迫不急待 迫不及待', '一愁莫展 一筹莫展', '默守成规 墨守成规', '穿流不息 川流不息'],
      ...['再接再励 再接再厉', '谈笑风声 谈笑风生', '震憾 震撼', '竟争 竞争', '竟赛 竞赛'],
      ...['竟标 竞标', '编缉 编辑', '通迅 通讯', '寒喧 寒暄', '产品己 产品已', '我门 我们'],
    ].map((pair) => pair.split(' ')) as [string, string][]
  ).map(([slip, now]): [RegExp, string] => [new RegExp(slip, 'g'), now]),
];
const LATIN_SLIPS = new Map(
  [
    ...['teh the', 'recieve receive', 'recieved received', 'seperate separate', 'untill until'],
    ...['occured occurred', 'occurence occurrence', 'definately definitely', 'wich which'],
    ...['accomodate accommodate', 'accomodation accommodation', 'adress address'],
    ...['goverment government', 'enviroment environment', 'comitee committee'],
    ...['commitee committee', 'comittee committee', 'begining beginning', 'beleive believe'],
    ...['calender calendar', 'concious conscious', 'embarass embarrass', 'existance existence'],
    ...['foriegn foreign', 'independant independent', 'neccessary necessary'],
    ...['necesary necessary', 'noticable noticeable', 'ocassion occasion', 'occassion occasion'],
    ...['persue pursue', 'posession possession', 'priviledge privilege', 'publically publicly'],
    ...['recomend recommend', 'reccomend recommend', 'refered referred', 'relevent relevant'],
    ...['succesful successful', 'sucessful successful', 'successfull successful'],
    ...['tommorow tomorrow', 'tommorrow tomorrow', 'truely truly', 'wierd weird'],
    ...['acheive achieve', 'maintainance maintenance', 'desicion decision', 'arguement argument'],
    ...[
      'buisness business',
      'collegue colleague',
      'explaination explanation',
      'garantee guarantee',
    ],
    ...['knowlege knowledge', 'liason liaison', 'milage mileage', 'mispell misspell'],
    ...['paralel parallel', 'questionaire questionnaire', 'responsability responsibility'],
    ...['schedual schedule', 'similiar similar', 'thier their', 'transfered transferred'],
  ].map((pair) => pair.split(' ') as [string, string]),
);
function slips(text: string): Slip[] {
  const kind = 'slip' as const;
  const chinese = HAN_SLIPS.flatMap(([slip, now]) =>
    every(text, slip).map(({ match: [was], at }) => {
      const after = /^[\u4e00-\u9fff]{0,2}/.exec(text.slice(at + was.length))![0];
      const more = was.length === 1 ? after.slice(0, 1) : was === '登陆' ? after : '';
      return {
        ...{ kind, from: at, to: at + was.length, now },
        words: `${was}${more} → ${now}${more}`,
      };
    }),
  );
  const latin = every(text, /\b[a-z]{3,}\b/gi).flatMap(({ match: [was], at }) => {
    const own = LATIN_SLIPS.get(was.toLowerCase());
    if (!own || /^[A-Z]{2}/.test(was)) return [];
    const now = /^[A-Z]/.test(was) ? own[0].toUpperCase() + own.slice(1) : own;
    return [{ kind, from: at, to: at + was.length, now, words: `${was} → ${now}` }];
  });
  return [...chinese, ...latin];
}

const FINDERS: Record<TidyKind, (text: string) => Slip[]> = {
  spaces,
  repeated,
  punctuation,
  slips,
};
/** What can be put right here, in order; of two at one place the first kind counts. */
function found(text: string, kinds: readonly TidyKind[]): Slip[] {
  const all = kinds.flatMap((kind) => FINDERS[kind](text));
  return all
    .filter(
      (one, i) => !all.slice(0, i).some((other) => one.from < other.to && other.from < one.to),
    )
    .sort((a, b) => a.from - b.from);
}
/** A text with that put right. */
export function tidied(text: string, kinds: readonly TidyKind[] = TIDY_KINDS): string {
  // Characters first: a sign that becomes another one has no space beside it.
  let now = text;
  for (const kind of ['slips', 'repeated', 'punctuation', 'spaces'] as const)
    if (kinds.includes(kind))
      now = found(now, [kind]).reduceRight(
        (all, one) => all.slice(0, one.from) + one.now + all.slice(one.to),
        now,
      );
  return now;
}

const PAIRS: Record<string, string> = {
  ...{ ')': '(', '）': '(', ']': '[', '】': '[', '》': '《', '”': '“', '」': '「', '』': '『' },
};
const OPENING: Record<string, string> = {
  ...{ '(': '(', '（': '(', '[': '[', '【': '[', '《': '《', '“': '“', '「': '「', '『': '『' },
};
/** Brackets and quotes that nothing closes. */
function open(text: string): (Flaw & { from: number })[] {
  const stack: { sign: string; at: number }[] = [];
  [...text].reduce((at, one) => {
    if (OPENING[one]) stack.push({ sign: OPENING[one], at });
    else if (PAIRS[one]) {
      const own = stack.map(({ sign }) => sign).lastIndexOf(PAIRS[one]);
      if (own >= 0) stack.splice(own);
    }
    return at + one.length;
  }, 0);
  const [first] = stack;
  return first
    ? [{ kind: 'open', from: first.at, words: text.slice(first.at, first.at + 30) }]
    : [];
}
const BLANK = new RegExp(
  [
    '\\[(?:[^\\]\\d]*\\b)?(?:name|date|amount|company|client|customer|title|address|number|insert|your|placeholder|TBD)\\b[^\\]\\d]*\\]',
    '\\[[^\\]\\d]*(?:名称|姓名|日期|金额|公司|地址|电话|填写|待)[^\\]\\d]*\\]',
    '\\b(?:TBD|TBC|TBA|TODO)\\b',
    'lorem ipsum',
    '待(?:补充|定|确认|填写?|完善)',
  ].join('|'),
  'gi',
);
const blank = (text: string): (Flaw & { from: number })[] => [
  ...every(text, BLANK).map(({ match: [words], at }) => ({
    kind: 'blank' as const,
    words,
    from: at,
  })),
  ...every(text, /(^|[^A-Za-z0-9])(X{2,4})(?![A-Za-z0-9])/g).map(
    ({ match: [, before, words], at }) => ({
      ...{ kind: 'blank' as const, words, from: at + before.length },
    }),
  ),
];

/** What is wrong with the form of a paragraph, in the order it comes. */
export function flaws(text: string): Flaw[] {
  return [...found(text, TIDY_KINDS).filter(({ words }) => words), ...open(text), ...blank(text)]
    .sort((a, b) => a.from - b.from)
    .map(({ kind, words }) => ({ kind, words }));
}
