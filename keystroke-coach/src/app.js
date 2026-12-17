(function () {
  'use strict';

  // Keystroke Coach: a typing and spelling coach. Word lists are queried live from the
  // workbook's "Vocab Lists" datasource (grade, week, theme, word, definition, sentence).
  // Three modes: Spelling test, Typing drill, Key focus. Stats live only for the session.

  var root = document.getElementById('app');
  var DS_NAME = 'Vocab Lists';
  var DRILL_WORDS = 12;

  // ---------------------------------------------------------------------------------------------
  // Extensions API plumbing
  // ---------------------------------------------------------------------------------------------
  function extractData(result) {
    return result && Array.isArray(result.data) ? result.data : [];
  }
  function getDataSources() {
    var wb = tableau.extensions.workbook;
    if (wb && typeof wb.getAllDataSourcesAsync === 'function') { return wb.getAllDataSourcesAsync(); }
    var wc = tableau.extensions.worksheetContent;
    if (wc && wc.worksheet && typeof wc.worksheet.getDataSourcesAsync === 'function') {
      return wc.worksheet.getDataSourcesAsync();
    }
    return Promise.resolve([]);
  }
  function pickDataSource(list) {
    var found = null;
    (list || []).forEach(function (ds) { if (!found && ds && ds.name === DS_NAME) { found = ds; } });
    return found || ((list && list.length) ? list[0] : null);
  }
  function renderError(msg) {
    root.textContent = '';
    var p = document.createElement('p');
    p.className = 'error';
    p.textContent = 'Data unavailable: ' + msg;
    root.appendChild(p);
  }

  // ---------------------------------------------------------------------------------------------
  // Helpers
  // ---------------------------------------------------------------------------------------------
  function el(tag, cls, text) {
    var e = document.createElement(tag);
    if (cls) { e.className = cls; }
    if (text !== undefined && text !== null) { e.textContent = text; }
    return e;
  }
  function shuffle(arr) {
    var a = arr.slice();
    for (var i = a.length - 1; i > 0; i--) {
      var j = Math.floor(Math.random() * (i + 1));
      var t = a[i]; a[i] = a[j]; a[j] = t;
    }
    return a;
  }
  function escapeRe(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
  function button(text, cls, onClick) {
    var b = el('button', cls || 'btn', text);
    b.type = 'button';
    b.addEventListener('click', function (ev) { ev.stopPropagation(); onClick(ev); });
    return b;
  }

  // ---------------------------------------------------------------------------------------------
  // Keyboard model
  // ---------------------------------------------------------------------------------------------
  var KEY_ROWS = ['qwertyuiop', 'asdfghjkl', 'zxcvbnm'];
  var FINGERS = {
    q: 'L4', a: 'L4', z: 'L4',
    w: 'L3', s: 'L3', x: 'L3',
    e: 'L2', d: 'L2', c: 'L2',
    r: 'L1', f: 'L1', v: 'L1', t: 'L1', g: 'L1', b: 'L1',
    y: 'R1', h: 'R1', n: 'R1', u: 'R1', j: 'R1', m: 'R1',
    i: 'R2', k: 'R2',
    o: 'R3', l: 'R3',
    p: 'R4',
    ' ': 'T'
  };
  var FINGER_NAMES = {
    L4: 'left pinky', L3: 'left ring finger', L2: 'left middle finger', L1: 'left index finger',
    R1: 'right index finger', R2: 'right middle finger', R3: 'right ring finger', R4: 'right pinky',
    T: 'thumb'
  };
  var KEY_POS = {};
  KEY_ROWS.forEach(function (row, r) {
    for (var c = 0; c < row.length; c++) { KEY_POS[row[c]] = { r: r, c: c + (r === 1 ? 0.25 : r === 2 ? 0.75 : 0) }; }
  });
  function adjacentKeys(a, b) {
    var p = KEY_POS[a], q = KEY_POS[b];
    if (!p || !q) { return false; }
    return Math.abs(p.r - q.r) <= 1 && Math.abs(p.c - q.c) <= 1.25 && a !== b;
  }
  var KEY_GROUPS = [
    { id: 'home', label: 'Home row', keys: 'asdfghjkl' },
    { id: 'top', label: 'Top row', keys: 'qwertyuiop' },
    { id: 'bottom', label: 'Bottom row', keys: 'zxcvbnm' },
    { id: 'left', label: 'Left hand', keys: 'qwertasdfgzxcvb' },
    { id: 'right', label: 'Right hand', keys: 'yuiophjklnm' },
    { id: 'trouble', label: 'My trouble keys', keys: '' }
  ];

  // ---------------------------------------------------------------------------------------------
  // Spelling coach: classify a miss and give a tip
  // ---------------------------------------------------------------------------------------------
  var THEME_TIPS = {
    'Silent e': 'A silent e at the end makes the vowel say its name: kit → kite.',
    'Vowel teams': 'When two vowels go walking, the first one usually does the talking: ai, ay, ee, ea.',
    'Doubled consonants': 'A short vowel before a two-syllable word’s middle often means a double letter: rab-bit.',
    'Plurals es and ies': 'Add -es after s, x, ch, sh. Change y to i and add -es after a consonant + y.',
    'Homophones': 'These words sound alike but mean different things. Use the definition to pick the spelling.',
    'ie and ei': 'I before E, except after C, or when it sounds like A, as in neighbor and weigh.',
    'Silent letters': 'Some letters are silent: the k in knight, the w in wrist, the b in thumb.',
    'tion and sion': '-tion is the most common ending; -sion often follows an s or d sound: vision, decision.',
    'Tricky words': 'Break it into chunks you can say: Feb-ru-ar-y, Wed-nes-day, sep-a-rate.'
  };

  function classifyMiss(typed, target) {
    var t = typed.toLowerCase(), w = target.toLowerCase();
    if (!t) { return 'No answer typed.'; }
    if (t.length === w.length) {
      var diffs = [];
      for (var i = 0; i < w.length; i++) { if (t[i] !== w[i]) { diffs.push(i); } }
      if (diffs.length === 2 && diffs[1] === diffs[0] + 1 && t[diffs[0]] === w[diffs[1]] && t[diffs[1]] === w[diffs[0]]) {
        return 'Two letters swapped: “' + w[diffs[0]] + w[diffs[1]] + '”, not “' + t[diffs[0]] + t[diffs[1]] + '”.';
      }
      if (diffs.length === 1) {
        var i1 = diffs[0];
        if (adjacentKeys(t[i1], w[i1])) {
          return 'Looks like a typing slip: you hit “' + t[i1] + '”, which sits next to “' + w[i1] + '”.';
        }
        return 'One wrong letter: “' + t[i1] + '” should be “' + w[i1] + '”.';
      }
    }
    if (t.length === w.length - 1) {
      for (var j = 0; j < w.length; j++) {
        if (w.slice(0, j) + w.slice(j + 1) === t) {
          if ((j > 0 && w[j - 1] === w[j]) || w[j + 1] === w[j]) { return 'Missing a double letter: “' + w[j] + w[j] + '”.'; }
          return 'Missing a letter: “' + w[j] + '”.';
        }
      }
    }
    if (t.length === w.length + 1) {
      for (var k = 0; k < t.length; k++) {
        if (t.slice(0, k) + t.slice(k + 1) === w) { return 'One extra letter: “' + t[k] + '”.'; }
      }
    }
    return 'Several letters are different. Try saying it in chunks.';
  }

  // ---------------------------------------------------------------------------------------------
  // Data
  // ---------------------------------------------------------------------------------------------
  var words = [];          // { word, definition, sentence, grade, week, theme, listId }
  var lists = [];          // { id, label, words: [] }
  var QUERY = {
    fields: [
      { fieldCaption: 'Grade', sortDirection: 'ASC', sortPriority: 1 },
      { fieldCaption: 'Week', sortDirection: 'ASC', sortPriority: 2 },
      { fieldCaption: 'Theme' },
      { fieldCaption: 'Word' },
      { fieldCaption: 'Definition' },
      { fieldCaption: 'Sentence' }
    ]
  };
  function buildLists(rows) {
    var byId = {};
    words = [];
    lists = [];
    rows.forEach(function (r) {
      var w = String(r['Word'] || '').trim();
      if (!w) { return; }
      var item = {
        word: w,
        definition: String(r['Definition'] || ''),
        sentence: String(r['Sentence'] || ''),
        grade: r['Grade'],
        week: r['Week'],
        theme: String(r['Theme'] || '')
      };
      item.listId = 'g' + item.grade + 'w' + item.week;
      if (!byId[item.listId]) {
        byId[item.listId] = { id: item.listId, label: 'Grade ' + item.grade + ' · Week ' + item.week + ': ' + item.theme, words: [] };
        lists.push(byId[item.listId]);
      }
      byId[item.listId].words.push(item);
      words.push(item);
    });
    lists.sort(function (a, b) {
      var x = a.words[0], y = b.words[0];
      return (x.grade - y.grade) || (x.week - y.week);
    });
  }
  function currentWords() {
    if (state.listId === 'all') { return words; }
    for (var i = 0; i < lists.length; i++) { if (lists[i].id === state.listId) { return lists[i].words; } }
    return words;
  }

  // ---------------------------------------------------------------------------------------------
  // State
  // ---------------------------------------------------------------------------------------------
  var state = {
    mode: 'spell',            // spell | type | keys
    listId: null,
    keyGroup: 'home',
    keyStats: {},             // key -> { hits, misses, ms }
    session: { spelled: 0, spelledRight: 0, chars: 0, errors: 0, typingMs: 0 },
    missed: {},               // word -> item, for "words to practice"
    spell: null,
    drill: null
  };
  var ui = {};

  function keyStat(k) {
    if (!state.keyStats[k]) { state.keyStats[k] = { hits: 0, misses: 0, ms: 0 }; }
    return state.keyStats[k];
  }
  function troubleKeys() {
    return Object.keys(state.keyStats).filter(function (k) {
      var s = state.keyStats[k];
      return /^[a-z]$/.test(k) && s.misses > 0;
    }).sort(function (a, b) {
      var sa = state.keyStats[a], sb = state.keyStats[b];
      return (sb.misses / (sb.hits + sb.misses)) - (sa.misses / (sa.hits + sa.misses)) || sb.misses - sa.misses;
    }).slice(0, 5);
  }

  // ---------------------------------------------------------------------------------------------
  // Layout
  // ---------------------------------------------------------------------------------------------
  function buildLayout() {
    root.textContent = '';
    var app = el('div', 'coach-app');

    var top = el('header', 'topbar');
    var brand = el('div', 'brand');
    brand.appendChild(el('span', 'brand-mark', 'K'));
    brand.appendChild(el('span', 'brand-name', 'Keystroke Coach'));
    top.appendChild(brand);

    var tabs = el('nav', 'tabs');
    tabs.setAttribute('role', 'tablist');
    ui.tabs = {};
    [['spell', 'Spelling test'], ['type', 'Typing drill'], ['keys', 'Key focus']].forEach(function (t) {
      var b = button(t[1], 'tab', function () { setMode(t[0]); });
      b.setAttribute('role', 'tab');
      ui.tabs[t[0]] = b;
      tabs.appendChild(b);
    });
    top.appendChild(tabs);

    var listWrap = el('label', 'list-pick');
    listWrap.appendChild(el('span', 'list-label', 'Word list'));
    ui.listSelect = el('select', 'select');
    listWrap.appendChild(ui.listSelect);
    top.appendChild(listWrap);
    app.appendChild(top);

    var main = el('div', 'main');
    var left = el('section', 'practice-col');
    ui.stage = el('div', 'stage card');
    left.appendChild(ui.stage);
    var kbCard = el('div', 'card kb-card');
    var kbHead = el('div', 'kb-head');
    ui.kbTitle = el('h2', null, 'Keyboard');
    kbHead.appendChild(ui.kbTitle);
    ui.kbLegend = el('span', 'kb-legend', 'Darker orange = missed more often this session');
    kbHead.appendChild(ui.kbLegend);
    kbCard.appendChild(kbHead);
    ui.keyboard = el('div', 'keyboard');
    kbCard.appendChild(ui.keyboard);
    left.appendChild(kbCard);
    main.appendChild(left);

    var panel = el('aside', 'panel');
    var stats = el('div', 'stats');
    ui.statWpm = statBox(stats, 'WPM');
    ui.statAcc = statBox(stats, 'Accuracy');
    ui.statSpell = statBox(stats, 'Spelled right');
    ui.statKeys = statBox(stats, 'Trouble keys');
    panel.appendChild(stats);
    var missCard = el('section', 'card');
    missCard.appendChild(el('h2', null, 'Words to practice'));
    ui.missList = el('div', 'miss-list');
    missCard.appendChild(ui.missList);
    ui.missBtn = button('Drill these words', 'btn small', function () { drillMissed(); });
    missCard.appendChild(ui.missBtn);
    panel.appendChild(missCard);
    var help = el('section', 'card help');
    help.appendChild(el('h2', null, 'How it works'));
    help.appendChild(el('p', null, 'Spelling test: read the clue, type the word, press Enter.'));
    help.appendChild(el('p', null, 'Typing drill: type the line exactly. The keyboard shows the next key and finger.'));
    help.appendChild(el('p', null, 'Key focus: practice words that use the keys you pick.'));
    panel.appendChild(help);
    main.appendChild(panel);
    app.appendChild(main);

    ui.source = el('footer', 'source', 'Loading word lists from ' + DS_NAME + '…');
    app.appendChild(ui.source);
    root.appendChild(app);

    buildKeyboard();
    document.addEventListener('keydown', onKey);
  }

  function statBox(parent, label) {
    var box = el('div', 'stat');
    box.appendChild(el('span', 'stat-label', label));
    var v = el('span', 'stat-value', '–');
    box.appendChild(v);
    parent.appendChild(box);
    return v;
  }

  function fillListSelect() {
    ui.listSelect.textContent = '';
    lists.forEach(function (l) {
      var o = el('option', null, l.label + ' (' + l.words.length + ')');
      o.value = l.id;
      ui.listSelect.appendChild(o);
    });
    var all = el('option', null, 'All lists (' + words.length + ' words)');
    all.value = 'all';
    ui.listSelect.appendChild(all);
    ui.listSelect.value = state.listId;
    ui.listSelect.addEventListener('change', function () {
      state.listId = ui.listSelect.value;
      setMode(state.mode);
    });
  }

  // ---------------------------------------------------------------------------------------------
  // Keyboard view
  // ---------------------------------------------------------------------------------------------
  function buildKeyboard() {
    ui.keyboard.textContent = '';
    ui.keys = {};
    KEY_ROWS.forEach(function (row, r) {
      var rowEl = el('div', 'kb-row kb-row-' + r);
      for (var i = 0; i < row.length; i++) {
        var k = row[i];
        var keyEl = el('div', 'key finger-' + FINGERS[k], k.toUpperCase());
        if (k === 'f' || k === 'j') { keyEl.classList.add('bump'); }
        ui.keys[k] = keyEl;
        rowEl.appendChild(keyEl);
      }
      ui.keyboard.appendChild(rowEl);
    });
    var spaceRow = el('div', 'kb-row');
    var space = el('div', 'key space finger-T', 'space');
    ui.keys[' '] = space;
    spaceRow.appendChild(space);
    ui.keyboard.appendChild(spaceRow);
  }

  function heatColor(rate) {
    // Sequential light → dark orange, 6 steps. 0 misses stays neutral.
    var steps = ['#fde7cf', '#fbc994', '#f8a65c', '#f08233', '#d9611a', '#a84311'];
    return steps[Math.min(steps.length - 1, Math.floor(rate * steps.length * 1.5))];
  }

  function paintKeyboard(nextKey, targets) {
    Object.keys(ui.keys).forEach(function (k) {
      var keyEl = ui.keys[k];
      var s = state.keyStats[k];
      keyEl.classList.remove('next', 'target');
      keyEl.style.background = '';
      keyEl.style.color = '';
      keyEl.removeAttribute('title');
      if (s && s.misses > 0) {
        var rate = s.misses / (s.hits + s.misses);
        keyEl.style.background = heatColor(rate);
        keyEl.style.color = rate > 0.3 ? '#fff' : '#3a1d06';
        keyEl.title = k.toUpperCase() + ': missed ' + s.misses + ' of ' + (s.hits + s.misses);
      } else if (s && s.hits) {
        keyEl.title = (k === ' ' ? 'Space' : k.toUpperCase()) + ': ' + s.hits + ' correct, no misses';
      }
      if (targets && targets.indexOf(k) >= 0) { keyEl.classList.add('target'); }
      if (nextKey !== null && nextKey !== undefined && k === nextKey.toLowerCase()) { keyEl.classList.add('next'); }
    });
  }

  // ---------------------------------------------------------------------------------------------
  // Panel
  // ---------------------------------------------------------------------------------------------
  function updateStats() {
    var s = state.session;
    var mins = s.typingMs / 60000;
    ui.statWpm.textContent = mins > 0.05 ? String(Math.round((s.chars / 5) / mins)) : '–';
    var total = s.chars + s.errors;
    ui.statAcc.textContent = total ? Math.round(100 * s.chars / total) + '%' : '–';
    ui.statSpell.textContent = s.spelled ? s.spelledRight + ' / ' + s.spelled : '–';
    var tk = troubleKeys();
    ui.statKeys.textContent = tk.length ? tk.map(function (k) { return k.toUpperCase(); }).join(' ') : '–';

    ui.missList.textContent = '';
    var missed = Object.keys(state.missed);
    if (!missed.length) {
      ui.missList.appendChild(el('p', 'muted', 'Words you miss will show up here.'));
      ui.missBtn.style.display = 'none';
    } else {
      missed.forEach(function (w) { ui.missList.appendChild(el('span', 'chip', w)); });
      ui.missBtn.style.display = '';
    }
  }

  // ---------------------------------------------------------------------------------------------
  // Modes
  // ---------------------------------------------------------------------------------------------
  function setMode(mode) {
    state.mode = mode;
    Object.keys(ui.tabs).forEach(function (k) {
      ui.tabs[k].classList.toggle('active', k === mode);
      ui.tabs[k].setAttribute('aria-selected', k === mode ? 'true' : 'false');
    });
    state.spell = null;
    state.drill = null;
    if (mode === 'spell') { startSpelling(shuffle(currentWords())); }
    else if (mode === 'type') { startDrill(pickDrillWords(currentWords()), null, 'Typing drill'); }
    else { showKeyFocus(); }
  }

  // ----- Spelling test --------------------------------------------------------------------------
  function startSpelling(items) {
    state.spell = { queue: items.slice(), total: items.length, done: 0, right: 0, retried: {}, missedRound: [], current: null, answered: false };
    paintKeyboard(null, null);
    ui.kbTitle.textContent = 'Keyboard';
    nextSpellWord();
  }

  function blankSentence(item) {
    var re = new RegExp('\\b' + escapeRe(item.word) + '\\b', 'gi');
    return item.sentence.replace(re, '_____');
  }

  function speak(text) {
    try {
      if (!window.speechSynthesis) { return; }
      window.speechSynthesis.cancel();
      var u = new SpeechSynthesisUtterance(text);
      u.rate = 0.85;
      window.speechSynthesis.speak(u);
    } catch (e) { /* speech unavailable in this host */ }
  }

  function nextSpellWord() {
    var sp = state.spell;
    if (!sp.queue.length) { spellingSummary(); return; }
    sp.current = sp.queue.shift();
    sp.answered = false;
    sp.hintShown = false;
    var item = sp.current;

    ui.stage.textContent = '';
    var head = el('div', 'stage-head');
    head.appendChild(el('span', 'eyebrow', 'Spelling test · word ' + (sp.done + 1) + ' of ' + sp.total));
    head.appendChild(el('span', 'theme-tag', item.theme));
    ui.stage.appendChild(head);

    ui.stage.appendChild(el('p', 'clue', item.definition));
    ui.stage.appendChild(el('p', 'sentence', '“' + blankSentence(item) + '”'));

    var tools = el('div', 'tools');
    if (window.speechSynthesis) {
      tools.appendChild(button('🔊 Hear the word', 'btn ghost', function () { speak(item.word); focusAnswer(); }));
      tools.appendChild(button('🔊 Hear the sentence', 'btn ghost', function () { speak(item.sentence); focusAnswer(); }));
    }
    var hintBtn = button('Show first letter', 'btn ghost', function () {
      sp.hintShown = true;
      ui.hint.textContent = 'Starts with “' + item.word[0] + '” and has ' + item.word.length + ' letters.';
      focusAnswer();
    });
    tools.appendChild(hintBtn);
    ui.stage.appendChild(tools);
    ui.hint = el('p', 'hint');
    ui.stage.appendChild(ui.hint);

    var form = el('div', 'answer-row');
    ui.answer = el('input', 'answer');
    ui.answer.type = 'text';
    ui.answer.setAttribute('spellcheck', 'false');
    ui.answer.setAttribute('autocomplete', 'off');
    ui.answer.setAttribute('autocorrect', 'off');
    ui.answer.setAttribute('autocapitalize', 'off');
    ui.answer.setAttribute('aria-label', 'Type the word');
    ui.answer.placeholder = 'Type the word…';
    ui.answer.addEventListener('keydown', function (ev) {
      if (ev.key === 'Enter') {
        ev.preventDefault();
        ev.stopPropagation();
        if (sp.answered) { nextSpellWord(); } else { checkSpelling(); }
      }
    });
    form.appendChild(ui.answer);
    ui.checkBtn = button('Check', 'btn', function () { if (sp.answered) { nextSpellWord(); } else { checkSpelling(); } });
    form.appendChild(ui.checkBtn);
    ui.stage.appendChild(form);
    ui.feedback = el('div', 'feedback');
    ui.stage.appendChild(ui.feedback);
    focusAnswer();
  }

  function focusAnswer() { if (ui.answer) { ui.answer.focus(); } }

  function renderDiff(target, typed) {
    var wrap = el('span', 'diff');
    for (var i = 0; i < target.length; i++) {
      var ok = typed[i] && typed[i].toLowerCase() === target[i].toLowerCase();
      wrap.appendChild(el('span', ok ? 'd-ok' : 'd-bad', target[i]));
    }
    return wrap;
  }

  function checkSpelling() {
    var sp = state.spell;
    var item = sp.current;
    var typed = ui.answer.value.trim();
    if (!typed) { ui.hint.textContent = 'Type your best guess first.'; return; }
    sp.answered = true;
    ui.answer.readOnly = true;
    ui.checkBtn.textContent = 'Next word';
    ui.feedback.textContent = '';
    var right = typed.toLowerCase() === item.word.toLowerCase();
    var first = !sp.retried[item.word];
    if (first) { state.session.spelled++; }
    if (right) {
      if (first) { state.session.spelledRight++; sp.right++; }
      sp.done++;
      ui.feedback.className = 'feedback good';
      ui.feedback.appendChild(el('p', 'fb-title', '✓ Correct! ' + item.word));
      if (!first) { ui.feedback.appendChild(el('p', null, 'Nice recovery. You fixed it on the second try.')); }
      delete state.missed[item.word];
    } else {
      ui.feedback.className = 'feedback bad';
      ui.feedback.appendChild(el('p', 'fb-title', '✗ Not quite.'));
      var cmp = el('p', 'compare');
      cmp.appendChild(el('span', 'muted', 'You typed '));
      cmp.appendChild(el('span', 'typed', typed));
      cmp.appendChild(el('span', 'muted', ' · Correct spelling '));
      cmp.appendChild(renderDiff(item.word, typed));
      ui.feedback.appendChild(cmp);
      ui.feedback.appendChild(el('p', null, classifyMiss(typed, item.word)));
      if (THEME_TIPS[item.theme]) { ui.feedback.appendChild(el('p', 'tip', 'Tip: ' + THEME_TIPS[item.theme])); }
      state.missed[item.word] = item;
      if (first) {
        sp.missedRound.push(item);
        sp.retried[item.word] = true;
        // Bring the word back a few words later for another try.
        sp.queue.splice(Math.min(3, sp.queue.length), 0, item);
        ui.feedback.appendChild(el('p', 'muted', 'This word will come back for another try.'));
      } else {
        sp.done++;
      }
    }
    updateStats();
    ui.checkBtn.focus();
  }

  function spellingSummary() {
    var sp = state.spell;
    ui.stage.textContent = '';
    ui.stage.appendChild(el('span', 'eyebrow', 'Spelling test complete'));
    ui.stage.appendChild(el('h2', 'big', sp.right + ' of ' + sp.total + ' right the first time'));
    if (sp.missedRound.length) {
      ui.stage.appendChild(el('p', null, 'Words to keep practicing:'));
      var chips = el('div', 'chips');
      sp.missedRound.forEach(function (it) { chips.appendChild(el('span', 'chip', it.word)); });
      ui.stage.appendChild(chips);
    } else {
      ui.stage.appendChild(el('p', null, 'A perfect list. Try typing it fast in the Typing drill.'));
    }
    var row = el('div', 'tools');
    var missedItems = sp.missedRound.slice();
    if (missedItems.length) {
      row.appendChild(button('Type the missed words', 'btn', function () {
        state.mode = 'type';
        setTabs('type');
        startDrill(repeatTo(missedItems, DRILL_WORDS), null, 'Typing drill · missed words');
      }));
      row.appendChild(button('Retest missed words', 'btn ghost', function () { startSpelling(shuffle(missedItems)); }));
    }
    row.appendChild(button('New spelling test', 'btn ghost', function () { startSpelling(shuffle(currentWords())); }));
    ui.stage.appendChild(row);
  }

  function setTabs(mode) {
    Object.keys(ui.tabs).forEach(function (k) {
      ui.tabs[k].classList.toggle('active', k === mode);
      ui.tabs[k].setAttribute('aria-selected', k === mode ? 'true' : 'false');
    });
  }

  // ----- Typing drill ---------------------------------------------------------------------------
  function repeatTo(items, n) {
    var out = [];
    while (out.length < n) { out = out.concat(shuffle(items)); }
    return out.slice(0, n);
  }
  function pickDrillWords(items) { return repeatTo(items, Math.min(DRILL_WORDS, Math.max(items.length, 6))); }

  function startDrill(items, targets, title) {
    var text = items.map(function (it) { return it.word; }).join(' ');
    state.drill = { text: text, pos: 0, errAt: {}, correct: 0, errors: 0, start: 0, last: 0, done: false, targets: targets, title: title, items: items };
    ui.kbTitle.textContent = targets ? 'Keyboard · target keys outlined' : 'Keyboard · next key glows';
    renderDrill();
  }

  function renderDrill() {
    var d = state.drill;
    ui.stage.textContent = '';
    var head = el('div', 'stage-head');
    head.appendChild(el('span', 'eyebrow', d.title));
    ui.drillLive = el('span', 'live-stats');
    head.appendChild(ui.drillLive);
    ui.stage.appendChild(head);

    ui.typeBox = el('div', 'typebox');
    ui.typeBox.setAttribute('tabindex', '0');
    ui.typeBox.setAttribute('aria-label', 'Typing area. Type the text shown.');
    ui.chars = [];
    for (var i = 0; i < d.text.length; i++) {
      var ch = d.text[i];
      var span = el('span', 'ch' + (ch === ' ' ? ' sp' : ''), ch === ' ' ? '·' : ch);
      ui.chars.push(span);
      ui.typeBox.appendChild(span);
    }
    ui.focusNote = el('div', 'focus-note', 'Click here, then start typing');
    ui.typeBox.appendChild(ui.focusNote);
    ui.typeBox.addEventListener('focus', function () { ui.typeBox.classList.add('focused'); });
    ui.typeBox.addEventListener('blur', function () { ui.typeBox.classList.remove('focused'); });
    ui.typeBox.addEventListener('click', function () { ui.typeBox.focus(); });
    ui.stage.appendChild(ui.typeBox);
    ui.fingerHint = el('p', 'finger-hint');
    ui.stage.appendChild(ui.fingerHint);
    ui.typeBox.focus();
    refreshDrill();
  }

  function refreshDrill() {
    var d = state.drill;
    ui.chars.forEach(function (s, i) {
      s.classList.toggle('done', i < d.pos);
      s.classList.toggle('cur', i === d.pos && !d.done);
      s.classList.toggle('miss', !!d.errAt[i] && i < d.pos);
    });
    var next = d.done ? null : d.text[d.pos];
    paintKeyboard(next, d.targets);
    if (next !== null && next !== undefined) {
      var finger = FINGER_NAMES[FINGERS[next.toLowerCase()]];
      var label = next === ' ' ? 'Space' : (next === next.toUpperCase() && next !== next.toLowerCase() ? 'Shift + ' + next : next);
      ui.fingerHint.textContent = 'Next: ' + label + (finger ? ' (' + finger + ')' : '');
    }
    var mins = d.start ? (Date.now() - d.start) / 60000 : 0;
    var wpm = mins > 0.02 ? Math.round((d.correct / 5) / mins) : 0;
    var tot = d.correct + d.errors;
    ui.drillLive.textContent = (wpm ? wpm + ' WPM · ' : '') + (tot ? Math.round(100 * d.correct / tot) + '% accuracy' : '');
  }

  function drillKey(ev) {
    var d = state.drill;
    if (!d || d.done) { return false; }
    var k = ev.key;
    if (k.length !== 1) { return false; }   // ignore Shift, arrows, etc.
    if (ev.ctrlKey || ev.metaKey || ev.altKey) { return false; }
    var now = Date.now();
    if (!d.start) { d.start = now; d.last = now; }
    var expected = d.text[d.pos];
    var stat = keyStat(expected.toLowerCase());
    if (k === expected) {
      stat.hits++;
      stat.ms += now - d.last;
      d.last = now;
      d.correct++;
      state.session.chars++;
      d.pos++;
      if (d.pos >= d.text.length) { finishDrill(); return true; }
    } else {
      if (!d.errAt[d.pos]) { stat.misses++; }
      d.errAt[d.pos] = true;
      d.errors++;
      state.session.errors++;
      var cur = ui.chars[d.pos];
      cur.classList.remove('shake');
      void cur.offsetWidth;
      cur.classList.add('shake');
    }
    refreshDrill();
    updateStats();
    return true;
  }

  function finishDrill() {
    var d = state.drill;
    d.done = true;
    var ms = Date.now() - d.start;
    state.session.typingMs += ms;
    refreshDrill();
    updateStats();
    var mins = ms / 60000;
    var wpm = mins > 0 ? Math.round((d.correct / 5) / mins) : 0;
    var acc = Math.round(100 * d.correct / (d.correct + d.errors));
    var missedKeys = {};
    Object.keys(d.errAt).forEach(function (i) { missedKeys[d.text[i].toLowerCase()] = true; });
    var mk = Object.keys(missedKeys).map(function (k) { return k === ' ' ? 'space' : k.toUpperCase(); });

    var done = el('div', 'drill-done');
    done.appendChild(el('h2', 'big', wpm + ' WPM · ' + acc + '% accuracy'));
    done.appendChild(el('p', null, mk.length ? 'Keys you missed this line: ' + mk.join(', ') : 'No misses. Clean line!'));
    var row = el('div', 'tools');
    row.appendChild(button('Next line', 'btn', function () {
      if (state.mode === 'keys') { startKeyDrill(); }
      else { startDrill(pickDrillWords(d.items.length >= 6 ? d.items : currentWords()), null, d.title); }
    }));
    if (mk.length) {
      row.appendChild(button('Practice my trouble keys', 'btn ghost', function () {
        state.mode = 'keys';
        state.keyGroup = 'trouble';
        setTabs('keys');
        showKeyFocus();
      }));
    }
    done.appendChild(row);
    ui.fingerHint.textContent = '';
    ui.stage.appendChild(done);
    ui.focusNote.style.display = 'none';
  }

  function drillMissed() {
    var items = Object.keys(state.missed).map(function (w) { return state.missed[w]; });
    if (!items.length) { return; }
    state.mode = 'type';
    setTabs('type');
    startDrill(repeatTo(items, DRILL_WORDS), null, 'Typing drill · words to practice');
  }

  // ----- Key focus ------------------------------------------------------------------------------
  function groupKeys(id) {
    if (id === 'trouble') { return troubleKeys(); }
    for (var i = 0; i < KEY_GROUPS.length; i++) { if (KEY_GROUPS[i].id === id) { return KEY_GROUPS[i].keys.split(''); } }
    return [];
  }

  function showKeyFocus() {
    ui.stage.textContent = '';
    var head = el('div', 'stage-head');
    head.appendChild(el('span', 'eyebrow', 'Key focus · pick the keys to practice'));
    ui.stage.appendChild(head);
    var chips = el('div', 'group-chips');
    var tk = troubleKeys();
    KEY_GROUPS.forEach(function (g) {
      var label = g.id === 'trouble' ? g.label + (tk.length ? ' (' + tk.join(' ').toUpperCase() + ')' : '') : g.label;
      var b = button(label, 'group-chip' + (state.keyGroup === g.id ? ' active' : ''), function () {
        state.keyGroup = g.id;
        showKeyFocus();
      });
      if (g.id === 'trouble' && !tk.length) {
        b.disabled = true;
        b.title = 'Miss a few keys in a drill first';
      }
      chips.appendChild(b);
    });
    ui.stage.appendChild(chips);
    if (state.keyGroup === 'trouble' && !tk.length) { state.keyGroup = 'home'; }
    var keys = groupKeys(state.keyGroup);
    paintKeyboard(null, keys);
    ui.kbTitle.textContent = 'Keyboard · target keys outlined';
    var pool = wordsForKeys(keys);
    ui.stage.appendChild(el('p', 'muted', pool.note));
    var row = el('div', 'tools');
    row.appendChild(button('Start key drill', 'btn', function () { startKeyDrill(); }));
    ui.stage.appendChild(row);
  }

  // Score each word by the share of its letters that use the target keys.
  function wordsForKeys(keys) {
    function score(w) {
      var letters = w.toLowerCase().replace(/[^a-z]/g, '');
      if (!letters.length) { return 0; }
      var n = 0;
      for (var i = 0; i < letters.length; i++) { if (keys.indexOf(letters[i]) >= 0) { n++; } }
      return n / letters.length;
    }
    var fromList = currentWords().filter(function (it) { return score(it.word) >= 0.5; });
    if (fromList.length >= 6) {
      return { items: fromList, note: fromList.length + ' words from this list use mostly these keys.' };
    }
    var ranked = words.slice().sort(function (a, b) { return score(b.word) - score(a.word); }).slice(0, 15);
    return { items: ranked, note: 'This list has few words for these keys, so the drill pulls the best matches from all lists.' };
  }

  function startKeyDrill() {
    var keys = groupKeys(state.keyGroup);
    var pool = wordsForKeys(keys);
    var g = KEY_GROUPS.filter(function (x) { return x.id === state.keyGroup; })[0];
    startDrill(repeatTo(pool.items, DRILL_WORDS), keys, 'Key focus · ' + (g ? g.label : 'keys'));
  }

  // ---------------------------------------------------------------------------------------------
  // Input routing
  // ---------------------------------------------------------------------------------------------
  function onKey(ev) {
    var tag = ev.target && ev.target.tagName;
    if (tag === 'INPUT' || tag === 'SELECT' || tag === 'TEXTAREA') { return; }
    if (state.drill && !state.drill.done && (state.mode === 'type' || state.mode === 'keys')) {
      if (tag === 'BUTTON' && (ev.key === 'Enter' || ev.key === ' ')) {
        // A focused button should not swallow drill keystrokes: move focus to the typing box.
        ui.typeBox.focus();
      }
      if (drillKey(ev)) { ev.preventDefault(); }
    }
  }

  // ---------------------------------------------------------------------------------------------
  // Boot: render first, then initialize and query live.
  // ---------------------------------------------------------------------------------------------
  function boot() {
    if (!root) { return; }
    if (!window.tableau || !tableau.extensions) { renderError('Extensions API not loaded'); return; }
    buildLayout();
    ui.stage.appendChild(el('p', 'muted', 'Loading word lists…'));

    tableau.extensions.initializeAsync().then(function () {
      return getDataSources();
    }).then(function (list) {
      var ds = pickDataSource(list);
      if (!ds) { throw new Error('no data source found in the workbook'); }
      return ds.queryAsync(QUERY).then(function (result) {
        var rows = extractData(result);
        if (!rows.length) { throw new Error('the word list query returned no rows'); }
        buildLists(rows);
        if (!words.length) { throw new Error('no words found in the Word field'); }
        state.listId = lists.length ? lists[0].id : 'all';
        fillListSelect();
        ui.source.textContent = 'Word lists loaded from ' + (ds.name || DS_NAME) + ' · ' +
          lists.length + ' lists · ' + words.length + ' words · loaded ' +
          new Date().toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' }) +
          ' · Practice stats are kept for this session only.';
        updateStats();
        setMode('spell');
      });
    }).catch(function (err) {
      renderError((err && (err.message || err.errorCode)) || String(err));
    });
  }

  boot();
})();
