(function () {
  'use strict';

  // Grid Grazer: a math grid game. Steer the grazer, munch every number that fits the rule,
  // dodge the Glitches. Every number on the board is a real figure queried live from the
  // Superstore published datasource (units ordered or dollars sold for one sub-category,
  // in one city, in one month).

  var root = document.getElementById('app');
  var DS_NAME = 'Superstore Datasource';
  var COLS = 6;
  var ROWS = 5;
  var START_LIVES = 3;

  // ---------------------------------------------------------------------------------------------
  // Extensions API plumbing
  // ---------------------------------------------------------------------------------------------
  function extractData(result) {
    return result && Array.isArray(result.data) ? result.data : [];
  }

  function getDataSources() {
    var wb = tableau.extensions.workbook;
    if (wb && typeof wb.getAllDataSourcesAsync === 'function') {
      return wb.getAllDataSourcesAsync();
    }
    var wc = tableau.extensions.worksheetContent;
    if (wc && wc.worksheet && typeof wc.worksheet.getDataSourcesAsync === 'function') {
      return wc.worksheet.getDataSourcesAsync();
    }
    return Promise.resolve([]);
  }

  function pickDataSource(list) {
    var found = null;
    (list || []).forEach(function (ds) {
      if (!found && ds && ds.name === DS_NAME) { found = ds; }
    });
    return found || ((list && list.length) ? list[0] : null);
  }

  function renderError(msg) {
    stopLoop();
    root.textContent = '';
    var p = document.createElement('p');
    p.className = 'error';
    p.textContent = 'Data unavailable: ' + msg;
    root.appendChild(p);
  }

  // ---------------------------------------------------------------------------------------------
  // Small helpers
  // ---------------------------------------------------------------------------------------------
  function el(tag, cls, text) {
    var e = document.createElement(tag);
    if (cls) { e.className = cls; }
    if (text !== undefined && text !== null) { e.textContent = text; }
    return e;
  }
  function randInt(a, b) { return a + Math.floor(Math.random() * (b - a + 1)); }
  function pick(arr) { return arr[Math.floor(Math.random() * arr.length)]; }
  function shuffle(arr) {
    var a = arr.slice();
    for (var i = a.length - 1; i > 0; i--) {
      var j = Math.floor(Math.random() * (i + 1));
      var t = a[i]; a[i] = a[j]; a[j] = t;
    }
    return a;
  }
  // Take k values, spreading across distinct values first and repeating only if needed.
  function sampleSpread(arr, k) {
    var out = [];
    while (out.length < k) { out = out.concat(shuffle(arr)); }
    return out.slice(0, k);
  }
  var MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  function fmtMonth(v) {
    var s = String(v || '');
    var m = /^(\d{4})-(\d{2})/.exec(s);
    return m ? MONTHS[parseInt(m[2], 10) - 1] + ' ' + m[1] : s;
  }

  // ---------------------------------------------------------------------------------------------
  // Rules: each has a label, a test, and a coach explanation for right and wrong answers.
  // ---------------------------------------------------------------------------------------------
  function multipleRule(k) {
    return {
      id: 'mult' + k,
      text: 'Multiples of ' + k,
      test: function (n) { return n % k === 0; },
      why: function (n, ok) {
        if (ok) { return n + ' = ' + k + ' × ' + (n / k) + '.'; }
        var q = Math.floor(n / k);
        if (q === 0) { return n + ' is smaller than ' + k + ', so it can’t be a multiple.'; }
        return n + ' falls between ' + k + ' × ' + q + ' = ' + (k * q) + ' and ' +
          k + ' × ' + (q + 1) + ' = ' + (k * (q + 1)) + '.';
      }
    };
  }
  function factorRule(t) {
    return {
      id: 'fact' + t,
      text: 'Factors of ' + t,
      cap: t,
      test: function (n) { return n > 0 && t % n === 0; },
      why: function (n, ok) {
        if (ok) { return t + ' ÷ ' + n + ' = ' + (t / n) + ', no remainder.'; }
        if (n > t) { return n + ' is bigger than ' + t + ', so it can’t divide it.'; }
        return t + ' ÷ ' + n + ' = ' + Math.floor(t / n) + ' remainder ' + (t % n) + '.';
      }
    };
  }
  function smallestFactor(n) {
    for (var d = 2; d * d <= n; d++) { if (n % d === 0) { return d; } }
    return 0;
  }
  var PRIME_RULE = {
    id: 'prime',
    text: 'Prime numbers',
    test: function (n) { return n > 1 && smallestFactor(n) === 0; },
    why: function (n, ok) {
      if (ok) { return n + ' is prime: only 1 × ' + n + ' makes it.'; }
      if (n === 1) { return '1 isn’t prime. Primes have exactly two factors.'; }
      var d = smallestFactor(n);
      return n + ' = ' + d + ' × ' + (n / d) + ', so it isn’t prime.';
    }
  };
  var SQUARE_RULE = {
    id: 'square',
    text: 'Perfect squares',
    test: function (n) { var r = Math.round(Math.sqrt(n)); return r * r === n; },
    why: function (n, ok) {
      var r = Math.floor(Math.sqrt(n));
      if (ok) { return r + ' × ' + r + ' = ' + n + '.'; }
      return n + ' sits between ' + r + ' × ' + r + ' = ' + (r * r) + ' and ' +
        (r + 1) + ' × ' + (r + 1) + ' = ' + ((r + 1) * (r + 1)) + '.';
    }
  };
  var EVEN_RULE = {
    id: 'even',
    text: 'Even numbers',
    test: function (n) { return n % 2 === 0; },
    why: function (n, ok) {
      if (ok) { return n + ' = 2 × ' + (n / 2) + '.'; }
      return n + ' is odd: 2 × ' + ((n - 1) / 2) + ' + 1.';
    }
  };

  var ODD_RULE = {
    id: 'odd',
    text: 'Odd numbers',
    test: function (n) { return n % 2 === 1; },
    why: function (n, ok) {
      if (ok) { return n + ' is odd: 2 × ' + ((n - 1) / 2) + ' + 1.'; }
      return n + ' is even: 2 × ' + (n / 2) + '.';
    }
  };

  // Rules the player can pick. Each gets a number cap that keeps the board fair.
  var MULTIPLE_CHOICES = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12];
  var FACTOR_CHOICES = [12, 18, 24, 30, 36, 48, 60, 72];
  var PICKER_KINDS = [
    { id: 'adventure', label: 'Adventure: a new rule every level' },
    { id: 'mult', label: 'Multiples of…' },
    { id: 'fact', label: 'Factors of…' },
    { id: 'prime', label: 'Prime numbers' },
    { id: 'square', label: 'Perfect squares' },
    { id: 'even', label: 'Even numbers' },
    { id: 'odd', label: 'Odd numbers' }
  ];
  function chosenRule(kind, n) {
    var r;
    if (kind === 'mult') {
      r = multipleRule(n);
      r.cap = Math.min(144, Math.max(50, n * 12));
    } else if (kind === 'fact') {
      r = factorRule(n);
    } else if (kind === 'prime') {
      r = Object.assign({}, PRIME_RULE, { cap: 100 });
    } else if (kind === 'square') {
      r = Object.assign({}, SQUARE_RULE, { cap: 144 });
    } else if (kind === 'even') {
      r = Object.assign({}, EVEN_RULE, { cap: 60 });
    } else if (kind === 'odd') {
      r = Object.assign({}, ODD_RULE, { cap: 60 });
    }
    return r || null;
  }

  // Difficulty bands. Levels past the last band reuse it, with faster, more numerous Glitches.
  var BANDS = [
    { cap: 50, rules: [EVEN_RULE, multipleRule(2), multipleRule(5), multipleRule(10)] },
    { cap: 60, rules: [multipleRule(3), multipleRule(4), multipleRule(5)] },
    { cap: 84, rules: [multipleRule(6), multipleRule(7), factorRule(24), factorRule(36)] },
    { cap: 100, rules: [multipleRule(8), multipleRule(9), PRIME_RULE, factorRule(48)] },
    { cap: 144, rules: [multipleRule(11), multipleRule(12), PRIME_RULE, SQUARE_RULE,
      factorRule(60), factorRule(72)] }
  ];

  // ---------------------------------------------------------------------------------------------
  // Data: turn live Superstore rows into a pool of numbers, each with its real-world story.
  // ---------------------------------------------------------------------------------------------
  var byValue = {};      // value -> [ { kind, story } ]
  var pointCount = 0;
  var loadedAt = null;

  var QUERY = {
    fields: [
      { fieldCaption: 'Sub-Category' },
      { fieldCaption: 'City' },
      { fieldCaption: 'State/Province' },
      { fieldCaption: 'Order Date', function: 'TRUNC_MONTH', fieldAlias: 'Month' },
      { fieldCaption: 'Quantity', function: 'SUM', fieldAlias: 'Units' },
      { fieldCaption: 'Sales', function: 'SUM', fieldAlias: 'Sales', maxDecimalPlaces: 0 }
    ],
    filters: [
      {
        field: { fieldCaption: 'Sales', function: 'SUM' },
        filterType: 'QUANTITATIVE_NUMERICAL',
        quantitativeFilterType: 'RANGE',
        min: 2,
        max: 144
      }
    ]
  };

  function addPoint(n, item) {
    if (!isFinite(n) || n < 1 || n > 144) { return; }
    if (!byValue[n]) { byValue[n] = []; }
    byValue[n].push(item);
    pointCount++;
  }

  function buildPool(rows) {
    byValue = {};
    pointCount = 0;
    rows.forEach(function (r) {
      var sub = r['Sub-Category'];
      var place = r['City'] + ', ' + r['State/Province'];
      var when = fmtMonth(r['Month']);
      var units = Math.round(Number(r['Units']));
      var sales = Math.round(Number(r['Sales']));
      addPoint(units, {
        kind: 'qty',
        story: units + ' ' + sub + (units === 1 ? ' item' : ' items') + ' ordered in ' + place + ' in ' + when + '.'
      });
      addPoint(sales, {
        kind: '$',
        story: '$' + sales + ' of ' + sub + ' sold in ' + place + ' in ' + when + '.'
      });
    });
  }

  // ---------------------------------------------------------------------------------------------
  // Game state
  // ---------------------------------------------------------------------------------------------
  var state = {
    mode: 'loading',          // loading | title | playing | paused | clear | over
    level: 1,
    score: 0,
    best: 0,
    lives: START_LIVES,
    rule: null,
    cap: 50,
    cells: [],                // { value, item, correct, eaten, el }
    player: { c: 0, r: 0 },
    enemies: [],              // { c, r, last, el }
    invulnUntil: 0,
    nextSpawn: 0,
    maxEnemies: 1,
    speed: 1500,
    lastRuleId: null,
    choice: { kind: 'adventure', n: 7 }  // what the player picked to munch
  };
  var ui = {};
  var loopId = null;

  function band() { return BANDS[Math.min(state.level - 1, BANDS.length - 1)]; }
  function cellAt(c, r) { return state.cells[r * COLS + c]; }
  function remaining() {
    return state.cells.filter(function (x) { return x.correct && !x.eaten; }).length;
  }

  // ---------------------------------------------------------------------------------------------
  // Layout
  // ---------------------------------------------------------------------------------------------
  function buildLayout() {
    root.textContent = '';
    var game = el('div', 'game');

    var top = el('header', 'topbar');
    var brand = el('div', 'brand');
    brand.appendChild(el('span', 'brand-mark'));
    brand.appendChild(el('span', 'brand-name', 'Grid Grazer'));
    top.appendChild(brand);
    var ruleWrap = el('div', 'rule-wrap');
    ruleWrap.appendChild(el('span', 'rule-label', 'Munch all the'));
    ui.rule = el('span', 'rule', '…');
    ruleWrap.appendChild(ui.rule);
    ui.changeRule = el('button', 'btn-link', 'Change rule');
    ui.changeRule.type = 'button';
    ui.changeRule.addEventListener('click', function (ev) {
      ev.stopPropagation();
      openPickerFromGame();
    });
    ruleWrap.appendChild(ui.changeRule);
    top.appendChild(ruleWrap);
    game.appendChild(top);

    var stage = el('main', 'stage');
    var boardWrap = el('div', 'board-wrap');
    ui.board = el('div', 'board');
    ui.board.setAttribute('tabindex', '0');
    ui.board.setAttribute('role', 'application');
    ui.board.setAttribute('aria-label', 'Game board. Arrow keys move, space munches.');
    ui.grid = el('div', 'grid');
    ui.sprites = el('div', 'sprites');
    ui.board.appendChild(ui.grid);
    ui.board.appendChild(ui.sprites);
    ui.overlay = el('div', 'overlay');
    ui.board.appendChild(ui.overlay);
    boardWrap.appendChild(ui.board);
    stage.appendChild(boardWrap);

    var panel = el('aside', 'panel');
    var stats = el('div', 'stats');
    ui.score = statBox(stats, 'Score');
    ui.levelStat = statBox(stats, 'Level');
    ui.left = statBox(stats, 'To munch');
    ui.lives = statBox(stats, 'Lives');
    panel.appendChild(stats);

    var storyCard = el('section', 'card story-card');
    storyCard.appendChild(el('h2', null, 'Where this number came from'));
    ui.story = el('p', 'story', 'Move onto a number to see its real-world story.');
    storyCard.appendChild(ui.story);
    panel.appendChild(storyCard);

    var coachCard = el('section', 'card coach-card');
    coachCard.appendChild(el('h2', null, 'Coach'));
    ui.coach = el('p', 'coach', 'Check each number against the rule before you munch.');
    coachCard.appendChild(ui.coach);
    panel.appendChild(coachCard);

    var help = el('section', 'card help');
    help.appendChild(el('h2', null, 'Controls'));
    help.appendChild(el('p', null, 'Arrows or WASD to move · Space or Enter to munch · P to pause.'));
    help.appendChild(el('p', null, 'Or click a square to step toward it, and click your own square to munch.'));
    panel.appendChild(help);
    stage.appendChild(panel);
    game.appendChild(stage);

    ui.source = el('footer', 'source', 'Loading numbers from ' + DS_NAME + '…');
    game.appendChild(ui.source);
    root.appendChild(game);

    ui.board.addEventListener('click', onBoardClick);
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

  // buttons: [{ text, onGo, secondary }]. The first one also fires on Enter/Space.
  // extra: an optional node (e.g. the rule picker) placed above the buttons.
  function showOverlay(title, lines, buttons, extra) {
    ui.overlay.textContent = '';
    var box = el('div', 'overlay-box');
    box.appendChild(el('h2', null, title));
    (lines || []).forEach(function (l) { box.appendChild(el('p', null, l)); });
    if (extra) { box.appendChild(extra); }
    ui.overlayAction = null;
    if (buttons && buttons.length) {
      var row = el('div', 'btn-row');
      buttons.forEach(function (bt, i) {
        var b = el('button', bt.secondary ? 'btn secondary' : 'btn', bt.text);
        b.type = 'button';
        b.addEventListener('click', function (ev) { ev.stopPropagation(); bt.onGo(); });
        row.appendChild(b);
        if (i === 0) { ui.overlayAction = bt.onGo; }
      });
      box.appendChild(row);
    }
    ui.overlay.appendChild(box);
    ui.overlay.classList.add('show');
  }

  // ---------------------------------------------------------------------------------------------
  // Rule picker
  // ---------------------------------------------------------------------------------------------
  function option(sel, value, label, selected) {
    var o = el('option', null, label);
    o.value = String(value);
    if (selected) { o.selected = true; }
    sel.appendChild(o);
  }

  function buildPicker() {
    var wrap = el('div', 'picker');
    var row = el('div', 'picker-row');
    var lab = el('label', 'picker-label', 'Munch all the');
    var kind = el('select', 'picker-select');
    kind.setAttribute('aria-label', 'Rule');
    PICKER_KINDS.forEach(function (k) { option(kind, k.id, k.label, k.id === state.choice.kind); });
    var num = el('select', 'picker-select num-select');
    num.setAttribute('aria-label', 'Number');
    row.appendChild(lab);
    row.appendChild(kind);
    row.appendChild(num);
    wrap.appendChild(row);
    var hint = el('p', 'picker-hint');
    wrap.appendChild(hint);

    function fillNumbers() {
      num.textContent = '';
      var list = kind.value === 'mult' ? MULTIPLE_CHOICES : (kind.value === 'fact' ? FACTOR_CHOICES : []);
      var current = state.choice.n;
      if (list.length && list.indexOf(current) < 0) { current = list[0]; }
      list.forEach(function (n) { option(num, n, String(n), n === current); });
      num.style.display = list.length ? '' : 'none';
      hint.textContent = kind.value === 'adventure'
        ? 'Rules get harder as you level up.'
        : 'Same rule every level, with new numbers and faster Glitches.';
    }
    kind.addEventListener('change', fillNumbers);
    fillNumbers();

    // Read the current selection into state.choice. Returns false if it can't build a board.
    wrap.commit = function () {
      var choice = { kind: kind.value, n: num.value ? parseInt(num.value, 10) : state.choice.n };
      if (choice.kind !== 'adventure') {
        var r = chosenRule(choice.kind, choice.n);
        if (!r || !tryBoard(r, r.cap)) {
          hint.textContent = 'There aren’t enough matching numbers in the data for that rule. Try another.';
          hint.classList.add('warn');
          return false;
        }
      }
      state.choice = choice;
      return true;
    };
    wrap.focusFirst = function () { kind.focus(); };
    return wrap;
  }

  function showPicker(title, lines, startText) {
    var picker = buildPicker();
    var go = function () {
      if (!picker.commit()) { return; }
      state.cells = [];
      state.lastRuleId = null;
      startGame();
    };
    showOverlay(title, lines, [{ text: startText || 'Start', onGo: go }], picker);
    picker.focusFirst();
  }

  function openPickerFromGame() {
    if (state.mode === 'loading') { return; }
    if (state.mode === 'playing') {
      stopLoop();
      state.mode = 'paused';
      state.pausedAt = Date.now();
    }
    var inGame = state.mode === 'paused' || state.mode === 'clear';
    var picker = buildPicker();
    var go = function () {
      if (!picker.commit()) { return; }
      state.cells = [];
      state.lastRuleId = null;
      startGame();
    };
    var buttons = [{ text: inGame ? 'Restart with this rule' : 'Start', onGo: go }];
    if (state.mode === 'paused') {
      buttons.push({ text: 'Keep playing', onGo: togglePause, secondary: true });
    }
    showOverlay('Choose what to munch', inGame ? ['Changing the rule starts a new game.'] : [], buttons, picker);
    picker.focusFirst();
  }
  function hideOverlay() {
    ui.overlay.classList.remove('show');
    ui.overlayAction = null;
  }

  // ---------------------------------------------------------------------------------------------
  // Board
  // ---------------------------------------------------------------------------------------------
  function makeBoard() {
    if (state.choice.kind !== 'adventure') {
      var r = chosenRule(state.choice.kind, state.choice.n);
      var cells = r ? tryBoard(r, r.cap) : null;
      if (cells) {
        state.rule = r;
        state.cap = r.cap;
      }
      return cells;
    }
    var b = band();
    var rules = shuffle(b.rules);
    // Prefer a rule other than the last one played.
    rules.sort(function (x, y) {
      return (x.id === state.lastRuleId ? 1 : 0) - (y.id === state.lastRuleId ? 1 : 0);
    });
    for (var i = 0; i < rules.length; i++) {
      var built = tryBoard(rules[i], b.cap);
      if (built) {
        state.rule = rules[i];
        state.lastRuleId = rules[i].id;
        state.cap = b.cap;
        return built;
      }
    }
    return null;
  }

  function tryBoard(rule, cap) {
    var maxV = rule.cap ? Math.min(rule.cap, cap) : cap;
    var vals = Object.keys(byValue).map(Number).filter(function (v) { return v >= 1 && v <= maxV; });
    var yes = vals.filter(rule.test);
    var no = vals.filter(function (v) { return !rule.test(v); });
    if (yes.length < 3 || no.length < 6) { return null; }
    var total = COLS * ROWS;
    var nYes = randInt(10, 13);
    var picks = shuffle(
      sampleSpread(yes, nYes).map(function (v) { return { v: v, ok: true }; })
        .concat(sampleSpread(no, total - nYes).map(function (v) { return { v: v, ok: false }; }))
    );
    return picks.map(function (p) {
      return { value: p.v, item: pick(byValue[p.v]), correct: p.ok, eaten: false, el: null };
    });
  }

  function renderBoard() {
    ui.grid.textContent = '';
    state.cells.forEach(function (cell, i) {
      var d = el('div', 'cell');
      d.setAttribute('data-i', String(i));
      var num = el('span', 'num', String(cell.value));
      d.appendChild(num);
      d.appendChild(el('span', 'tag', cell.item.kind));
      cell.el = d;
      ui.grid.appendChild(d);
    });
  }

  // ---------------------------------------------------------------------------------------------
  // Sprites
  // ---------------------------------------------------------------------------------------------
  function placeSprite(node, c, r) {
    node.style.transform = 'translate(' + (c * 100) + '%, ' + (r * 100) + '%)';
  }

  function makePlayer() {
    var p = el('div', 'sprite player');
    var body = el('div', 'grazer');
    body.appendChild(el('span', 'eye'));
    p.appendChild(body);
    ui.sprites.appendChild(p);
    ui.player = p;
    placeSprite(p, state.player.c, state.player.r);
  }

  function spawnEnemy(now) {
    var spots = [];
    for (var r = 0; r < ROWS; r++) {
      for (var c = 0; c < COLS; c++) {
        var edge = r === 0 || r === ROWS - 1 || c === 0 || c === COLS - 1;
        var far = Math.abs(c - state.player.c) + Math.abs(r - state.player.r) >= 4;
        if (edge && far) { spots.push({ c: c, r: r }); }
      }
    }
    if (!spots.length) { return; }
    var s = pick(spots);
    var node = el('div', 'sprite glitch spawning');
    var body = el('div', 'glitch-body');
    body.appendChild(el('span', 'g-eye left'));
    body.appendChild(el('span', 'g-eye right'));
    node.appendChild(body);
    ui.sprites.appendChild(node);
    placeSprite(node, s.c, s.r);
    setTimeout(function () { node.classList.remove('spawning'); }, 600);
    state.enemies.push({ c: s.c, r: s.r, last: now + 600, el: node });
  }

  function clearSprites() {
    ui.sprites.textContent = '';
    state.enemies = [];
  }

  // ---------------------------------------------------------------------------------------------
  // Flow
  // ---------------------------------------------------------------------------------------------
  function showTitle() {
    state.mode = 'title';
    state.cells = makeBoard() || [];
    renderBoard();
    clearSprites();
    updateRule();
    updateStats();
    showPicker('Grid Grazer', [
      'Steer your grazer and munch every number that fits the rule. Dodge the Glitches.',
      'Every number is a real Superstore figure: units ordered or dollars sold.'
    ], 'Start');
  }

  function startGame() {
    state.level = 1;
    state.score = 0;
    state.lives = START_LIVES;
    startLevel(true);
  }

  function startLevel(keepBoard) {
    if (!keepBoard || !state.cells.length) {
      var cells = makeBoard();
      if (!cells) { renderError('not enough numbers in the data to build a board'); return; }
      state.cells = cells;
    }
    renderBoard();
    clearSprites();
    state.player = { c: 0, r: 0 };
    makePlayer();
    var now = Date.now();
    state.maxEnemies = Math.min(1 + Math.floor(state.level / 2), 4);
    state.speed = Math.max(450, 1500 - (state.level - 1) * 150);
    state.nextSpawn = now + 2500;
    state.invulnUntil = now + 1000;
    state.mode = 'playing';
    hideOverlay();
    updateRule();
    updateStats();
    updateStory();
    setCoach('New rule: ' + state.rule.text.toLowerCase() + '. ' + remaining() + ' to find.', 'neutral');
    ui.board.focus();
    startLoop();
  }

  function nextLevel() {
    state.level++;
    startLevel(false);
  }

  function levelCleared() {
    state.mode = 'clear';
    var bonus = 50 * state.level;
    state.score += bonus;
    updateStats();
    stopLoop();
    showOverlay('Level ' + state.level + ' cleared!', [
      'You munched all the ' + state.rule.text.toLowerCase() + '. Bonus +' + bonus + '.',
      state.choice.kind === 'adventure'
        ? 'Next up: tougher rules, faster Glitches.'
        : 'Next up: same rule, new numbers, faster Glitches.'
    ], [
      { text: 'Next level', onGo: nextLevel },
      { text: 'Change rule', onGo: openPickerFromGame, secondary: true }
    ]);
  }

  function gameOver() {
    state.mode = 'over';
    stopLoop();
    state.best = Math.max(state.best, state.score);
    showOverlay('Game over', [
      'Score: ' + state.score + ' · Level ' + state.level,
      'Best this session: ' + state.best
    ], [
      { text: 'Play again', onGo: function () { state.cells = []; startGame(); } },
      { text: 'Change rule', onGo: openPickerFromGame, secondary: true }
    ]);
  }

  function togglePause() {
    if (state.mode === 'playing') {
      state.mode = 'paused';
      stopLoop();
      state.pausedAt = Date.now();
      showOverlay('Paused', ['Take a breath. The Glitches will wait.'], [
        { text: 'Resume', onGo: togglePause },
        { text: 'Change rule', onGo: openPickerFromGame, secondary: true }
      ]);
    } else if (state.mode === 'paused') {
      var shift = Date.now() - state.pausedAt;
      state.nextSpawn += shift;
      state.invulnUntil += shift;
      state.enemies.forEach(function (e) { e.last += shift; });
      state.mode = 'playing';
      hideOverlay();
      ui.board.focus();
      startLoop();
    }
  }

  // ---------------------------------------------------------------------------------------------
  // Actions
  // ---------------------------------------------------------------------------------------------
  function move(dc, dr) {
    if (state.mode !== 'playing') { return; }
    var c = Math.max(0, Math.min(COLS - 1, state.player.c + dc));
    var r = Math.max(0, Math.min(ROWS - 1, state.player.r + dr));
    if (c === state.player.c && r === state.player.r) { return; }
    state.player.c = c;
    state.player.r = r;
    placeSprite(ui.player, c, r);
    updateStory();
    checkCollision();
  }

  function munch() {
    if (state.mode !== 'playing') { return; }
    var cell = cellAt(state.player.c, state.player.r);
    if (!cell || cell.eaten) {
      setCoach('Nothing left to munch here. Find another number.', 'neutral');
      return;
    }
    ui.player.classList.remove('chomp');
    void ui.player.offsetWidth;
    ui.player.classList.add('chomp');
    if (cell.correct) {
      cell.eaten = true;
      cell.el.classList.add('eaten');
      state.score += 10 * state.level;
      setCoach('Yum! ' + state.rule.why(cell.value, true), 'good');
      updateStats();
      updateStory();
      if (remaining() === 0) { levelCleared(); }
    } else {
      cell.el.classList.remove('wrong');
      void cell.el.offsetWidth;
      cell.el.classList.add('wrong');
      setCoach('Not quite. ' + state.rule.why(cell.value, false), 'bad');
      loseLife();
    }
  }

  function loseLife() {
    state.lives--;
    updateStats();
    ui.board.classList.remove('hurt');
    void ui.board.offsetWidth;
    ui.board.classList.add('hurt');
    if (state.lives <= 0) { gameOver(); return; }
    state.invulnUntil = Date.now() + 1400;
    ui.player.classList.add('blink');
    setTimeout(function () { if (ui.player) { ui.player.classList.remove('blink'); } }, 1400);
  }

  function checkCollision() {
    if (state.mode !== 'playing' || Date.now() < state.invulnUntil) { return; }
    for (var i = 0; i < state.enemies.length; i++) {
      var e = state.enemies[i];
      if (e.c === state.player.c && e.r === state.player.r) {
        setCoach('A Glitch got you! Keep moving and watch the edges.', 'bad');
        // Bump the Glitch back to an edge so the player gets a breather.
        e.el.remove();
        state.enemies.splice(i, 1);
        state.nextSpawn = Date.now() + 1500;
        loseLife();
        return;
      }
    }
  }

  function stepEnemies(now) {
    state.enemies.forEach(function (e) {
      if (now - e.last < state.speed) { return; }
      e.last = now;
      var dc = state.player.c - e.c;
      var dr = state.player.r - e.r;
      var sc = 0;
      var sr = 0;
      if (Math.random() < 0.7) {
        if (Math.abs(dc) >= Math.abs(dr) && dc !== 0) { sc = dc > 0 ? 1 : -1; } else if (dr !== 0) { sr = dr > 0 ? 1 : -1; }
      } else {
        var dirs = [[1, 0], [-1, 0], [0, 1], [0, -1]];
        var d = pick(dirs);
        sc = d[0];
        sr = d[1];
      }
      e.c = Math.max(0, Math.min(COLS - 1, e.c + sc));
      e.r = Math.max(0, Math.min(ROWS - 1, e.r + sr));
      placeSprite(e.el, e.c, e.r);
    });
    checkCollision();
  }

  function tick() {
    if (state.mode !== 'playing') { return; }
    var now = Date.now();
    if (state.enemies.length < state.maxEnemies && now >= state.nextSpawn) {
      spawnEnemy(now);
      state.nextSpawn = now + 3000;
    }
    stepEnemies(now);
  }

  function startLoop() {
    stopLoop();
    loopId = setInterval(tick, 50);
  }
  function stopLoop() {
    if (loopId) { clearInterval(loopId); loopId = null; }
  }

  // ---------------------------------------------------------------------------------------------
  // Input
  // ---------------------------------------------------------------------------------------------
  function onKey(ev) {
    var k = ev.key;
    var tag = ev.target && ev.target.tagName;
    // Let focused buttons and dropdowns handle their own keys.
    if (tag === 'BUTTON' && (k === 'Enter' || k === ' ')) { return; }
    if (tag === 'SELECT' && k !== 'Enter') { return; }
    if (state.mode !== 'playing') {
      if ((k === 'Enter' || k === ' ') && ui.overlayAction) {
        ev.preventDefault();
        ui.overlayAction();
      } else if ((k === 'p' || k === 'P') && state.mode === 'paused') {
        togglePause();
      }
      return;
    }
    var handled = true;
    if (k === 'ArrowLeft' || k === 'a' || k === 'A') { move(-1, 0); }
    else if (k === 'ArrowRight' || k === 'd' || k === 'D') { move(1, 0); }
    else if (k === 'ArrowUp' || k === 'w' || k === 'W') { move(0, -1); }
    else if (k === 'ArrowDown' || k === 's' || k === 'S') { move(0, 1); }
    else if (k === ' ' || k === 'Enter') { munch(); }
    else if (k === 'p' || k === 'P') { togglePause(); }
    else { handled = false; }
    if (handled) { ev.preventDefault(); }
  }

  function onBoardClick(ev) {
    if (state.mode !== 'playing') { return; }
    var t = ev.target;
    while (t && t !== ui.board && !(t.getAttribute && t.getAttribute('data-i'))) { t = t.parentNode; }
    var i;
    if (t && t !== ui.board) {
      i = parseInt(t.getAttribute('data-i'), 10);
    } else {
      // Clicked a sprite layer: work out the square from the click position.
      var rect = ui.grid.getBoundingClientRect();
      var c0 = Math.floor((ev.clientX - rect.left) / (rect.width / COLS));
      var r0 = Math.floor((ev.clientY - rect.top) / (rect.height / ROWS));
      if (c0 < 0 || c0 >= COLS || r0 < 0 || r0 >= ROWS) { return; }
      i = r0 * COLS + c0;
    }
    var c = i % COLS;
    var r = Math.floor(i / COLS);
    var dc = c - state.player.c;
    var dr = r - state.player.r;
    if (dc === 0 && dr === 0) { munch(); return; }
    if (Math.abs(dc) >= Math.abs(dr)) { move(dc > 0 ? 1 : -1, 0); } else { move(0, dr > 0 ? 1 : -1); }
  }

  // ---------------------------------------------------------------------------------------------
  // Panel updates
  // ---------------------------------------------------------------------------------------------
  function updateRule() {
    ui.rule.textContent = state.rule ? state.rule.text : '…';
  }
  function updateStats() {
    ui.score.textContent = String(state.score);
    ui.levelStat.textContent = String(state.level);
    ui.left.textContent = state.cells.length ? String(remaining()) : '–';
    ui.lives.textContent = '';
    for (var i = 0; i < START_LIVES; i++) {
      ui.lives.appendChild(el('span', i < state.lives ? 'heart' : 'heart lost', '♥'));
    }
    ui.lives.setAttribute('aria-label', state.lives + ' lives left');
  }
  function updateStory() {
    var cell = cellAt(state.player.c, state.player.r);
    if (!cell) { return; }
    if (cell.eaten) {
      ui.story.textContent = 'Already munched: ' + cell.item.story;
    } else {
      ui.story.textContent = cell.value + ' → ' + cell.item.story;
    }
  }
  function setCoach(text, tone) {
    ui.coach.textContent = text;
    ui.coach.className = 'coach ' + (tone || 'neutral');
  }

  // ---------------------------------------------------------------------------------------------
  // Boot: render first, then initialize and query live.
  // ---------------------------------------------------------------------------------------------
  function boot() {
    if (!root) { return; }
    if (!window.tableau || !tableau.extensions) {
      renderError('Extensions API not loaded');
      return;
    }
    buildLayout();
    updateStats();
    showOverlay('Grid Grazer', ['Loading numbers from ' + DS_NAME + '…']);

    tableau.extensions.initializeAsync().then(function () {
      return getDataSources();
    }).then(function (list) {
      var ds = pickDataSource(list);
      if (!ds) { throw new Error('no data source found in the workbook'); }
      return ds.queryAsync(QUERY).then(function (result) {
        var rows = extractData(result);
        if (!rows.length) { throw new Error('the query returned no rows'); }
        buildPool(rows);
        loadedAt = new Date();
        ui.source.textContent = 'Numbers from a snapshot of ' + (ds.name || DS_NAME) +
          ': units ordered and dollars sold by sub-category, city and month · ' +
          pointCount.toLocaleString() + ' figures · loaded ' +
          loadedAt.toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' });
        showTitle();
      });
    }).catch(function (err) {
      renderError((err && (err.message || err.errorCode)) || String(err));
    });
  }

  boot();
})();
