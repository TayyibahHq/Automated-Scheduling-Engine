const JointScheduler = (function () {
  'use strict';

  const CONFIG = {
    MIDDLE_INPUT_SHEET: 'InputData',
    ELEM_INPUT_SHEET: 'ElementaryInputData',
    MIDDLE_OUTPUT_SHEET: 'MasterDailySchedule',
    ELEM_OUTPUT_SHEET: 'MasterElementarySchedule',
    MIDDLE_ERROR_SHEET: 'SchedulingErrors',
    ELEM_ERROR_SHEET: 'ElementarySchedulingErrors',
    TEACHER_SHEET: 'TeacherDaySchedule',
    SYNC_BACKUP_SHEET: 'CoreSyncBackup',

    PERIODS: 6,
    CORE_BLOCKS: 4,              // elementary core periods per class
    SPECIALS_PER_CLASS: 2,
    MIN_SYNC_SIZE: 2,

    // Middle school: canonical core names -> accepted spellings
    CORE_ALIASES: {
      'LA': ['la', 'ela', 'language arts', 'english language arts'],
      'Math': ['math', 'maths', 'mathematics'],
      'Science': ['science'],
      'SS': ['ss', 'social studies']
    },
    // Elementary: any of these (or text containing "core"/"homeroom", or combos like "Math/Science") is a Core row
    ELEM_CORE_ROW_ALIASES: [
      'core', 'cores', 'core subjects', 'all core', 'all cores', 'core teacher', 'homeroom', 'homeroom teacher',
      'self contained', 'classroom', 'academic', 'academics',
      'la', 'ela', 'language arts', 'english language arts', 'math', 'maths', 'mathematics',
      'science', 'ss', 'social studies'
    ],

    TEACHER_SCOPE: 'city',     // 'city': same name in two cities = two people. Use 'district' if one person works in several cities
    TAKEOVER_SCOPE: 'any',      // middle-school backup candidates mapped in the same 'city' or from 'any' city
    ALIGNMENT_SCOPE: 'district', // elementary alignment/backup pool across all schools ('district') or within a school ('city')
    ES_BACKUP_SCOPE: 'district',
    ES_SPECIAL_POOL: 'city',     // 'city' = a class's Special may be taught by ANY specialist (a teacher mapped to some Special) in the same city, any subject. 'class' = only rows mapped to that class

    MS_SPECIAL_POOL: 'city',                 // new: turns on middle-school balancing (falls back to ES setting if unset)
    REBALANCE_MIN_GAP: 2,                    // optional, 2 is the default, never go lower

    CORE_TEACHERS_TAKE_SPECIALS: true,   // replaces SPECIALS_MAY_USE_CORE_TEACHERS
    CORE_BACKUP_MIN_FREE: 1,             // free periods a backup needs; use 2 for a stricter test

    WEIGHT_MIDDLE: 1,
    WEIGHT_ELEMENTARY: 1,

    WRITE_PARTIAL_ON_INFEASIBLE: true,   // write with red OPEN cells when the data cannot be completed

    // ---- search effort (Apps Script hard limit is 6 min) ----
    TIME_BUDGET_MS: 200000,
    MAX_RESTARTS: 8,
    STALL_RESTARTS: 3,
    SA_ITERS_PER_EDGE: 300,
    SA_T_START: 3.0,
    SA_T_END: 0.1,
    SA_GROUP_PROB: 0.08,         // elementary: shift a whole grade's pattern together
    SA_ALIGN_PROB: 0.12,         // elementary: make two classes of a grade share a core period
    SA_SYNC_PROB: 0.15,          // middle: put two sections of a grade/subject in one period
    SA_COVERAGE_PROB: 0.15,      // both: free a qualified teacher for an uncovered Core
    SA_PLACE_PROB: 0.05,         // retry a lesson that is still unplaced
    EJECT_DEPTH: 6,
    RANDOM_SEED: 20241101
  };

  /* ------------------------------------------------------------------ */
  /*  Entry point                                                       */
  /* ------------------------------------------------------------------ */

  function generate() {
    const cfg = CONFIG;
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) throw new Error('Another scheduling run is in progress.');
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const msSheet = ss.getSheetByName(cfg.MIDDLE_INPUT_SHEET);
      const esSheet = ss.getSheetByName(cfg.ELEM_INPUT_SHEET);
      if (!msSheet && !esSheet) throw new Error('Neither ' + cfg.MIDDLE_INPUT_SHEET + ' nor ' + cfg.ELEM_INPUT_SHEET + ' was found.');

      const ms = msSheet ? parseMiddleInput_(msSheet.getDataRange().getValues(), cfg) : { rows: [], errors: [] };
      const es = esSheet ? parseElementaryInput_(esSheet.getDataRange().getValues(), cfg) : { rows: [], errors: [] };

      const result = solve_(ms.rows, es.rows, cfg);
      const val = validate_(result.classes, cfg, ms.rows, es.rows);

      const log = tag_(ms.errors, 'MS').concat(
        tag_(es.errors, 'ES'),
        result.log,
        buildFeasibilityLog_(result, cfg),
        buildOptimizationLog_(result, cfg),
        buildCoverageLog_(result),
        buildRequirementGapLog_(result, cfg),
        buildAlignmentLog_(result, cfg),
        buildUnplacedLog_(result),
        val.integrity, val.incomplete
      );
      const forMiddle = log.filter(function (e) { return e.scope !== 'ES'; });
      const forElem = log.filter(function (e) { return e.scope !== 'MS'; });

      const writeLogs = function () {
        if (msSheet) writeErrors_(getOrCreateSheet_(ss, cfg.MIDDLE_ERROR_SHEET), forMiddle);
        if (esSheet) writeErrors_(getOrCreateSheet_(ss, cfg.ELEM_ERROR_SHEET), forElem);
      };

      if (val.integrity.length) {
        writeLogs();
        throw new Error('Integrity check failed (a hard rule would be violated). Nothing was written; see the error sheets.');
      }
      if (val.incomplete.length && !cfg.WRITE_PARTIAL_ON_INFEASIBLE) {
        writeLogs();
        throw new Error('The data cannot be scheduled completely. Previous schedules left unchanged; see the error sheets.');
      }

      const msClasses = result.classes.filter(function (c) { return c.school === 'MS'; });
      const esClasses = result.classes.filter(function (c) { return c.school === 'ES'; });
      if (msSheet) writeSchedule_(getOrCreateSheet_(ss, cfg.MIDDLE_OUTPUT_SHEET), msClasses, cfg, 'MS');
      if (esSheet) writeSchedule_(getOrCreateSheet_(ss, cfg.ELEM_OUTPUT_SHEET), esClasses, cfg, 'ES');
      writeTeacherSchedules_(ss, result, ms.rows.concat(es.rows), cfg);
      writeSyncBackupSchedule_(ss, result, cfg);          // NEW
      writeLogs();

      const s = result.stats;
      ss.toast(
        (s.openCells ? 'PARTIAL: ' + s.openCells + ' open cell(s) (see OPEN CELL SUMMARY). ' : 'Complete, no open cells. ') +
        'Middle: ' + s.syncedCores + ' synced, ' + s.takeoverCovered + ' backup, ' + s.uncovered.length + ' uncovered. ' +
        'Elementary: ' + s.syncedElem + ' aligned, ' + s.backupElem + ' backup, ' + s.uncoveredE.length + ' uncovered.',
        'Joint schedule generated', 12);
    } catch (e) {
      SpreadsheetApp.getActiveSpreadsheet().toast(String(e.message || e), 'Scheduling failed', 15);
      throw e;
    } finally {
      lock.releaseLock();
    }
  }

  /* ------------------------------------------------------------------ */
  /*  Utilities                                                         */
  /* ------------------------------------------------------------------ */

  function norm_(s) { return String(s == null ? '' : s).trim().replace(/\s+/g, ' '); }
  function key_(s) { return norm_(s).toLowerCase(); }

  function extractGrade_(section) {
    const s = norm_(section);
    const m = s.match(/\d+/);
    if (m) return m[0].replace(/^0+(?=\d)/, '');
    return s.split(/[\s\-_]+/)[0].toUpperCase();
  }

  function mulberry32_(a) {
    return function () {
      a |= 0; a = a + 0x6D2B79F5 | 0;
      let t = Math.imul(a ^ a >>> 15, 1 | a);
      t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t;
      return ((t ^ t >>> 14) >>> 0) / 4294967296;
    };
  }

  function shuffle_(arr, rng) {
    const a = arr.slice();
    if (!rng) return a;
    for (let i = a.length - 1; i > 0; i--) {
      const j = Math.floor(rng() * (i + 1));
      const t = a[i]; a[i] = a[j]; a[j] = t;
    }
    return a;
  }

  function tag_(entries, scope) { entries.forEach(function (e) { e.scope = scope; }); return entries; }
  function teacherKeyOf_(cfg, city, teacher) { return cfg.TEACHER_SCOPE === 'city' ? key_(city) + '::' + key_(teacher) : key_(teacher); }
  function schoolName_(s) { return s === 'MS' ? 'Middle' : 'Elementary'; }

  function periodsText_(mask, N) {
    const out = [];
    for (let p = 0; p < N; p++) if (mask & (1 << p)) out.push('P' + (p + 1));
    return out.join(', ') || 'none';
  }

  function headerStart_(values) {
    if (!values.length) return 0;
    const h = values[0].map(function (c) { return key_(c); });
    return (h[2] === 'subject' || String(h[0] || '').indexOf('city') !== -1 || String(h[3] || '').indexOf('teacher') !== -1) ? 1 : 0;
  }

  function missingCellError_(rowNo, city, section, subject, teacher) {
    return {
      severity: 'INVALID INPUT', city: city, section: section, subject: subject, teacher: teacher,
      reason: 'Row ' + rowNo + ' is missing ' + [!city && 'City', !section && 'Grade/Section', !subject && 'Subject', !teacher && 'Teacher']
        .filter(Boolean).join(', ') + '. Row skipped.',
      suggestion: 'Fill in the missing cell(s) on row ' + rowNo + ' and re-run. Input data is never edited by the script.'
    };
  }

  /* ------------------------------------------------------------------ */
  /*  Parsing                                                           */
  /* ------------------------------------------------------------------ */

  function parseMiddleInput_(values, cfg) {
    const coreMap = {};
    Object.keys(cfg.CORE_ALIASES).forEach(function (canon) {
      coreMap[key_(canon).replace(/[._-]+/g, ' ')] = canon;
      cfg.CORE_ALIASES[canon].forEach(function (a) { coreMap[a] = canon; });
    });
    const rows = [], errors = [], seen = {};
    for (let i = headerStart_(values); i < values.length; i++) {
      const row = values[i], rowNo = i + 1;
      if (row.slice(0, 4).every(function (c) { return String(c).trim() === ''; })) continue;
      const city = norm_(row[0]), section = norm_(row[1]), subjRaw = norm_(row[2]), teacher = norm_(row[3]);
      if (!city || !section || !subjRaw || !teacher) { errors.push(missingCellError_(rowNo, city, section, subjRaw, teacher)); continue; }
      const alias = coreMap[subjRaw.toLowerCase().replace(/[._-]+/g, ' ')];
      const subject = alias || subjRaw;
      const classKey = 'MS||' + key_(city) + '||' + key_(section);
      const dupKey = classKey + '||' + subject.toLowerCase();
      if (seen[dupKey]) {
        errors.push({ severity: 'INVALID INPUT', city: city, section: section, subject: subjRaw, teacher: teacher,
          reason: 'Row ' + rowNo + ' duplicates row ' + seen[dupKey] + ' (same class and subject). Duplicate ignored.',
          suggestion: 'Delete row ' + rowNo + ' if it is a true duplicate.' });
        continue;
      }
      seen[dupKey] = rowNo;
      rows.push({
        school: 'MS', rowNo: rowNo, city: city, section: section, grade: extractGrade_(section), subject: subject,
        type: alias ? 'Core' : 'Special', teacher: teacher, classKey: classKey, cityKey: key_(city),
        teacherKey: teacherKeyOf_(cfg, city, teacher), nameKey: key_(teacher)
      });
    }
    return { rows: rows, errors: errors };
  }

  function isElemCore_(subject, coreSet) {
    const k = key_(subject).replace(/[._-]+/g, ' ');
    if (coreSet.has(k)) return true;
    if (/\b(core|homeroom)\b/.test(k)) return true;
    const toks = k.split(/\s*(?:\/|&|,|\+|\band\b)\s*/).filter(Boolean);
    return toks.length > 1 && toks.every(function (t) { return coreSet.has(t); });
  }

  function parseElementaryInput_(values, cfg) {
    const coreSet = new Set(cfg.ELEM_CORE_ROW_ALIASES.map(function (a) { return key_(a).replace(/[._-]+/g, ' '); }));
    const rows = [], errors = [], seen = {};
    for (let i = headerStart_(values); i < values.length; i++) {
      const row = values[i], rowNo = i + 1;
      if (row.slice(0, 4).every(function (c) { return String(c).trim() === ''; })) continue;
      const city = norm_(row[0]), section = norm_(row[1]), subject = norm_(row[2]), teacher = norm_(row[3]);
      if (!city || !section || !subject || !teacher) { errors.push(missingCellError_(rowNo, city, section, subject, teacher)); continue; }
      const isCore = isElemCore_(subject, coreSet);
      const classKey = 'ES||' + key_(city) + '||' + key_(section);
      const teacherKey = teacherKeyOf_(cfg, city, teacher);
      // same class + same subject + same teacher = a true duplicate (a different teacher is a different valid row)
      const dupKey = classKey + '||' + (isCore ? 'core|' : 'sp|') + key_(subject) + '|' + teacherKey;
      if (seen[dupKey]) {
        errors.push({ severity: 'INVALID INPUT', city: city, section: section, subject: subject, teacher: teacher,
          reason: 'Row ' + rowNo + ' duplicates row ' + seen[dupKey] + ' (same class, subject and teacher). Duplicate ignored.',
          suggestion: 'Delete row ' + rowNo + ' if it is a true duplicate.' });
        continue;
      }
      seen[dupKey] = rowNo;
      rows.push({
        school: 'ES', rowNo: rowNo, city: city, section: section, grade: extractGrade_(section), subject: subject,
        isCore: isCore, type: isCore ? 'Core' : 'Special', teacher: teacher, classKey: classKey, cityKey: key_(city),
        teacherKey: teacherKey, nameKey: key_(teacher)
      });
    }
    return { rows: rows, errors: errors };
  }

  /* ------------------------------------------------------------------ */
  /*  Lesson preparation                                                */
  /* ------------------------------------------------------------------ */

  function makeLesson_(r, type, block, extra) {
    return Object.assign({
      school: r.school, rowNo: r.rowNo, city: r.city, section: r.section, grade: r.grade, subject: r.subject, type: type,
      teacher: r.teacher, teacherKey: r.teacherKey, nameKey: r.nameKey, classKey: r.classKey, cityKey: r.cityKey,
      block: block || 0, period: null, sync: false, autoAdded: false, shared: false,
      origTeacherKey: r.teacherKey, origTeacher: r.teacher, takeoverTeacher: '', takeoverFree: []
    }, extra || {});
  }

  /**
   * Elementary: expand Core rows into blocks and pick exactly 2 Specials per class from that class's OWN mapped rows
   * (initial pick by lowest joint teacher load; overloads are repaired afterwards by relieveOverloads_).
   * Returns the chosen lessons (list) and the unchosen Special rows (spares). No teacher is ever substituted.
   */
  function buildElementary_(rows, cfg, rng, pressure, msLoad) {
    const N = cfg.PERIODS, nCore = cfg.CORE_BLOCKS, cap = cfg.SPECIALS_PER_CLASS;
    const cmp = function (x, y) { for (let i = 0; i < x.length; i++) if (x[i] !== y[i]) return x[i] - y[i]; return 0; };
    const tie = function () { return rng ? rng() : 0; };
    const byClass = new Map();
    rows.forEach(function (r) {
      if (!byClass.has(r.classKey)) byClass.set(r.classKey, { ref: r, cores: [], specials: [] });
      (r.isCore ? byClass.get(r.classKey).cores : byClass.get(r.classKey).specials).push(r);
    });
    const list = [], spares = [], issues = [], notes = [], load = new Map(msLoad);
    const bump = function (k, d) { load.set(k, (load.get(k) || 0) + d); };

    // ---- 1) Cores (fixed by the input)
    const states = [];
    shuffle_(Array.from(byClass.values()), rng).forEach(function (cl) {
      const ref = cl.ref;
      let cores = cl.cores;
      if (!cores.length) {
        issues.push({ severity: 'MISSING CORE ROW', scope: 'ES', city: ref.city, section: ref.section, subject: '', teacher: '',
          reason: 'Class has no Core row, so its ' + nCore + ' core periods cannot be assigned.',
          suggestion: 'Add a Core (homeroom) row for this class in ' + cfg.ELEM_INPUT_SHEET + '.' });
      } else if (cores.length > nCore) {
        issues.push({ severity: 'TOO MANY CORE ROWS', scope: 'ES', city: ref.city, section: ref.section, subject: '', teacher: '',
          reason: 'Class has ' + cores.length + ' Core rows but only ' + nCore + ' core periods exist.',
          suggestion: 'Reduce to at most ' + nCore + ' Core rows for this class.' });
        cores = cores.slice(0, nCore);
      }
      if (cores.length) {
        const base = Math.floor(nCore / cores.length), rem = nCore % cores.length, split = [];
        cores.forEach(function (r, i) {
          const n = base + (i < rem ? 1 : 0);
          split.push(r.teacher + ' ' + n);
          for (let b = 0; b < n; b++) { list.push(makeLesson_(r, 'Core', b)); bump(r.teacherKey, 1); }
        });
        if (cores.length > 1) {
          notes.push({ severity: 'CORE SPLIT', scope: 'ES', city: ref.city, section: ref.section, subject: 'Core', teacher: '',
            reason: nCore + ' core periods split across ' + cores.length + ' Core rows: ' + split.join(', ') + '. (Blocks may be shifted between these teachers only if that avoids an overload; see CORE SPLIT ADJUSTED.)', suggestion: '' });
        }
      }
      states.push({ ref: ref, all: cl.specials.slice(), total: cl.specials.length, chosen: [], spare: [] });
    });

    // ---- 2) Specials: only each class's OWN mapped rows
    states.forEach(function (st) {            // no choice first, so flexible classes see the real load
      if (st.total > cap) return;
      st.all.forEach(function (r) { st.chosen.push(r); bump(r.teacherKey, 1); });
      if (st.chosen.length < cap) {
        issues.push({ severity: 'MISSING SPECIAL', scope: 'ES', city: st.ref.city, section: st.ref.section, subject: '', teacher: '',
          reason: 'Class has ' + st.chosen.length + ' Special row(s) mapped; exactly ' + cap + ' are required. No teacher is substituted.',
          suggestion: 'Add the missing Special row(s) for this class in ' + cfg.ELEM_INPUT_SHEET + '.' });
      }
    });
    states.filter(function (st) { return st.total > cap; }).forEach(function (st) {
      const pend = st.all.slice();
      while (st.chosen.length < cap && pend.length) {
        let bi = -1, bs = null;
        pend.forEach(function (r, i) {
          const l = load.get(r.teacherKey) || 0;
          const dup = st.chosen.some(function (c) { return key_(c.subject) === key_(r.subject); }) ? 1 : 0;
          const sc = [l >= N ? 1 : 0, dup, l, tie()];
          if (!bs || cmp(sc, bs) < 0) { bs = sc; bi = i; }
        });
        const r = pend.splice(bi, 1)[0];
        st.chosen.push(r); bump(r.teacherKey, 1);
      }
      st.spare = pend;
    });

    // ---- 3) Emit
    states.forEach(function (st) {
      st.chosen.forEach(function (r) { list.push(makeLesson_(r, 'Special', 0)); });
      st.spare.forEach(function (r) { spares.push(makeLesson_(r, 'Special', 0)); });
    });
    return { list: list, spares: spares, issues: issues, notes: notes };
  }

  /**
   * Middle school: keep exactly 2 Specials (the rest become spares),
   * optionally rebalance Specials. `extraLoad` = lessons the same teachers already have in the elementary list.
   */
  function prepareMiddle_(rows, cfg, rng, extraLoad) {
    const N = cfg.PERIODS, cap = cfg.SPECIALS_PER_CLASS, log = [];
    let list = rows.map(function (r) { return makeLesson_(r, r.type, 0); });

    const qualified = new Map();
    list.forEach(function (a) {
      const pk = a.cityKey + '|' + a.subject.toLowerCase();
      if (!qualified.has(pk)) qualified.set(pk, new Map());
      qualified.get(pk).set(a.teacherKey, a.teacher);
    });

    // ---- auto-fill missing Cores
    const coreNames = Object.keys(cfg.CORE_ALIASES);
    const info = new Map(), load = new Map(extraLoad);
    list.forEach(function (a) {
      if (!info.has(a.classKey)) info.set(a.classKey, { ref: a, present: new Set() });
      if (a.type === 'Core') info.get(a.classKey).present.add(a.subject);
      load.set(a.teacherKey, (load.get(a.teacherKey) || 0) + 1);
    });
    const added = [];
    
    list = list.concat(added);

    // ---- exactly `cap` Specials per class
    const coreTeachers = new Set(), tload = new Map(extraLoad), byClass = new Map();
    list.forEach(function (a) {
      tload.set(a.teacherKey, (tload.get(a.teacherKey) || 0) + 1);
      if (a.type === 'Core') coreTeachers.add(a.teacherKey);
      else { if (!byClass.has(a.classKey)) byClass.set(a.classKey, []); byClass.get(a.classKey).push(a); }
    });
    const excluded = new Set();
    byClass.forEach(function (sp) {
      if (sp.length <= cap) return;
      shuffle_(sp, rng).sort(function (a, b) {
        return (coreTeachers.has(a.teacherKey) ? 1 : 0) - (coreTeachers.has(b.teacherKey) ? 1 : 0) ||
          (tload.get(a.teacherKey) || 0) - (tload.get(b.teacherKey) || 0);
      }).slice(cap).forEach(function (a) { excluded.add(a); });
    });
    const spares = Array.from(excluded);
    list = list.filter(function (a) { return !excluded.has(a); });

    return { list: list, log: log, spares: spares };
  }

  /**
   * Joint load repair. A class with more than 2 mapped Special rows may use any 2 of them (middle and elementary);
   * an elementary class with 2+ Core rows may shift a block between its own core teachers (each keeps >= 1 block).
   * When a teacher has more than N lessons, a BFS over teachers finds an augmenting path of such moves ending at a
   * teacher with spare capacity, and applies it. Only rows mapped to the same class are ever used: no substitution.
   */
   function relieveOverloads_(list, spares, cfg) {
    const N = cfg.PERIODS, notes = [];
    const load = new Map(), sload = new Map(), classes = new Map(), cores = [];
    let leveled = 0;
    list.forEach(function (a) { load.set(a.teacherKey, (load.get(a.teacherKey) || 0) + 1); });
    const slot = function (k) {
      if (!classes.has(k)) classes.set(k, { chosen: [], spare: [], groups: new Map(), school: '' });
      return classes.get(k);
    };
    list.forEach(function (a) {
      const c = slot(a.classKey);
      c.school = a.school;
      if (a.type === 'Special') { c.chosen.push(a); sload.set(a.teacherKey, (sload.get(a.teacherKey) || 0) + 1); return; }
      cores.push(a);
      if (a.school === 'ES') {
        const gk = a.teacherKey + '|' + key_(a.subject);
        if (!c.groups.has(gk)) c.groups.set(gk, []);
        c.groups.get(gk).push(a);
      }
    });
    spares.forEach(function (s) { const c = slot(s.classKey); c.school = c.school || s.school; c.spare.push(s); });
    const coreT = new Set(cores.map(function (a) { return a.teacherKey; }));
    // esSpecialsOnly = true: only elementary Special swaps (used by the balancing phase)
    const moves = function (tk, esSpecialsOnly) {
      const out = [];
      classes.forEach(function (c) {
        if (esSpecialsOnly && c.school !== 'ES') return;
        c.chosen.forEach(function (a, i) {
          if (a.teacherKey !== tk) return;
          c.spare.forEach(function (s, j) { if (s.teacherKey !== tk) out.push({ to: s.teacherKey, kind: 'sp', c: c, i: i, j: j }); });
        });
        if (esSpecialsOnly) return;
        if (c.groups.size > 1) c.groups.forEach(function (g1) {
          if (g1[0].teacherKey !== tk || g1.length < 2) return;
          c.groups.forEach(function (g2) {
            if (g2 !== g1 && g2.length && g2[0].teacherKey !== tk) out.push({ to: g2[0].teacherKey, kind: 'core', c: c, g1: g1, g2: g2 });
          });
        });
      });
      return out;
    };

    const apply = function (step, quiet) {
      const mv = step.mv;
      if (mv.kind === 'sp') {
        const a = mv.c.chosen[mv.i], s = mv.c.spare[mv.j];
        if (!a || !s || a.teacherKey !== step.from) return;
        mv.c.chosen[mv.i] = s; mv.c.spare[mv.j] = a;
        if (!quiet) notes.push({ severity: 'SPECIAL RE-SELECTED', scope: s.school, city: s.city, section: s.section, subject: s.subject, teacher: s.teacher,
          reason: 'This class has more than ' + cfg.SPECIALS_PER_CLASS + ' mapped Special rows. ' + s.subject + ' (' + s.teacher + ') was used instead of ' + a.subject + ' (' + a.teacher + ') so no teacher exceeds ' + N + ' lessons.',
          suggestion: 'Both rows are in your input for this class; nothing was substituted.' });
        load.set(a.teacherKey, (load.get(a.teacherKey) || 0) - 1);
        load.set(s.teacherKey, (load.get(s.teacherKey) || 0) + 1);
        sload.set(a.teacherKey, (sload.get(a.teacherKey) || 0) - 1);
        sload.set(s.teacherKey, (sload.get(s.teacherKey) || 0) + 1);
      } else {
        if (mv.g1.length < 2 || !mv.g2.length || mv.g1[0].teacherKey !== step.from) return;
        const L = mv.g1.pop(), T = mv.g2[0], old = L.teacher;
        L.subject = T.subject; L.teacher = T.teacher; L.teacherKey = T.teacherKey; L.nameKey = T.nameKey; L.rowNo = T.rowNo;
        L.origTeacherKey = T.teacherKey; L.origTeacher = T.teacher;
        mv.g2.push(L);
        notes.push({ severity: 'CORE SPLIT ADJUSTED', scope: 'ES', city: L.city, section: L.section, subject: 'Core', teacher: T.teacher,
          reason: 'One core block moved from ' + old + ' to ' + T.teacher + ' (both are Core teachers of this class in the input) so no teacher exceeds ' + N + ' lessons.',
          suggestion: 'Both teachers are mapped to this class; nothing was substituted.' });
        load.set(step.from, (load.get(step.from) || 0) - 1);
        load.set(T.teacherKey, (load.get(T.teacherKey) || 0) + 1);
      }
    };

    const pathTo = function (prev, goal) {
      const path = [];
      for (let k = goal; prev.get(k) !== null; k = prev.get(k).from) path.push(prev.get(k));
      return path.reverse();
    };

    // ---- Phase 1: remove overloads (a teacher with more than N lessons)
    const stuck = new Set();
    for (let guard = 0; guard < 5000; guard++) {
      let src = null;
      load.forEach(function (l, k) { if (src === null && l > N && !stuck.has(k)) src = k; });
      if (src === null) break;
      const prev = new Map([[src, null]]), queue = [src];
      let goal = null;
      for (let qi = 0; qi < queue.length && goal === null; qi++) {
        const tk = queue[qi], mv = moves(tk, false);
        for (let k = 0; k < mv.length; k++) {
          if (prev.has(mv[k].to)) continue;
          prev.set(mv[k].to, { from: tk, mv: mv[k] });
          queue.push(mv[k].to);
          if ((load.get(mv[k].to) || 0) < N) { goal = mv[k].to; break; }
        }
      }
      if (goal === null) { stuck.add(src); continue; }
      pathTo(prev, goal).forEach(function (st) { apply(st, false); });
    }

    // ---- Phase 2: level elementary Special load. Take a Special from the teacher with the most Specials and
    // pass it (through a chain of classes' own mapped rows) to a specialist who has at least 2 fewer.
    // Homeroom (Core) teachers are never the receiving end, so they stay free to act as backups.
    // Every move lowers the sum of squared loads, so this always terminates.
    
    const stuck2 = new Set();
    for (let guard = 0; guard < 20000; guard++) {
      let src = null, sl = 1;
      sload.forEach(function (l, k) { if (l > sl && !stuck2.has(k)) { sl = l; src = k; } });
      if (src === null) break;
      const prev = new Map([[src, null]]), queue = [src];
      let goal = null;
      for (let qi = 0; qi < queue.length && goal === null; qi++) {
        const tk = queue[qi], mv = moves(tk, true);
        for (let k = 0; k < mv.length; k++) {
          const to = mv[k].to;
          if (prev.has(to)) continue;
          prev.set(to, { from: tk, mv: mv[k] });
          queue.push(to);
          if (!coreT.has(to) && (sload.get(to) || 0) <= sl - 2 && (load.get(to) || 0) < N) { goal = to; break; }
        }
      }
      if (goal === null) { stuck2.add(src); continue; }
      pathTo(prev, goal).forEach(function (st) { apply(st, true); });
      leveled++;
      stuck2.clear();
    }
          // ---- Phase 3: spread elementary Specials across EVERY specialist in the same city, any Special subject.
    // A specialist = a teacher mapped to at least one Special in that city. When a lesson moves, it takes a subject
    // that teacher is mapped to (preferring one the class does not already have).
    // Homeroom (Core) teachers never receive, so they stay free as backups. Nobody goes above N lessons.
    // Every move lowers the sum of squared loads, so this always terminates.
    const MIN_GAP = Math.max(2, cfg.REBALANCE_MIN_GAP || 2);
    const allowCore = cfg.CORE_TEACHERS_TAKE_SPECIALS !== false;     // only when cores stay covered (checked below)
    const BACKUP_FREE = Math.max(1, cfg.CORE_BACKUP_MIN_FREE || 1);
    const poolOn = function (school) {
      const v = school === 'ES' ? cfg.ES_SPECIAL_POOL : (cfg.MS_SPECIAL_POOL || cfg.ES_SPECIAL_POOL);
      return v === 'city';
    };
    const poolKey = function (a) { return a.school + '|' + a.cityKey; };

    const spec = new Map();   // school|cityKey -> Map(teacherKey -> { name, subjects: [] })
    const addQ = function (a) {
      if (a.type !== 'Special' || !poolOn(a.school)) return;
      const pk = poolKey(a);
      if (!spec.has(pk)) spec.set(pk, new Map());
      const m = spec.get(pk);
      if (!m.has(a.teacherKey)) m.set(a.teacherKey, { name: a.teacher, subjects: [] });
      const subs = m.get(a.teacherKey).subjects;
      if (!subs.some(function (x) { return key_(x) === key_(a.subject); })) subs.push(a.subject);
    };
    classes.forEach(function (c) { c.chosen.forEach(addQ); c.spare.forEach(addQ); });

    // Core groups: city|grade|subject -> Set of Core teachers. Used to test "are all cores still covered?"
    const gradeOf = function (a) { return a.grade !== undefined ? a.grade : a.section; };   // adjust if section != grade
    const groups = new Map(), teacherGroups = new Map(), groupsByCity = new Map();
    cores.forEach(function (a) {
      const gk = a.school + '|' + a.cityKey + '|' + key_(gradeOf(a)) + '|' + key_(a.subject);
      if (!groups.has(gk)) groups.set(gk, new Set());
      groups.get(gk).add(a.teacherKey);
      if (!teacherGroups.has(a.teacherKey)) teacherGroups.set(a.teacherKey, new Set());
      teacherGroups.get(a.teacherKey).add(gk);
      const ck = a.school + '|' + a.cityKey;
      if (!groupsByCity.has(ck)) groupsByCity.set(ck, new Set());
      groupsByCity.get(ck).add(gk);
    });
    // Covered = every teacher in the group has another member with >= BACKUP_FREE free periods.
    // 'extra' is a teacher assumed to take one more lesson.
    const groupCovered = function (gk, extra) {
      const members = groups.get(gk);
      if (members.size < 2) return true;
      const free = function (o) { return N - (load.get(o) || 0) - (o === extra ? 1 : 0) >= BACKUP_FREE; };
      let ok = true;
      members.forEach(function (m) {
        let has = false;
        members.forEach(function (o) { if (o !== m && free(o)) has = true; });
        if (!has) ok = false;
      });
      return ok;
    };
    // A Core teacher may receive a Special only if every Core group in the city is covered now and stays covered.
    const coreMayReceive = function (tk, ck) {
      if (!allowCore) return false;
      const cityGroups = groupsByCity.get(ck);
      if (cityGroups) {
        let all = true;
        cityGroups.forEach(function (gk) { if (all && !groupCovered(gk, null)) all = false; });
        if (!all) return false;
      }
      const mine = teacherGroups.get(tk);
      let ok = true;
      if (mine) mine.forEach(function (gk) { if (ok && !groupCovered(gk, tk)) ok = false; });
      return ok;
    };

    const origin = new Map();   // assignment -> its original teacher/subject (one log line per lesson)
    for (let guard = 0; guard < 20000; guard++) {
      let best = null;
      classes.forEach(function (c) {
        c.chosen.forEach(function (a) {
          const pool = spec.get(poolKey(a));
          if (!pool) return;
          const d = load.get(a.teacherKey) || 0;
          const others = c.chosen.filter(function (o) { return o !== a; });
          const taken = others.map(function (o) { return key_(o.subject); });
          pool.forEach(function (info, tk) {
            if (tk === a.teacherKey) return;
            if (others.some(function (o) { return o.teacherKey === tk; })) return;   // keep variety inside the class
            const isCore = coreT.has(tk) ? 1 : 0;
            if (isCore && !coreMayReceive(tk, a.school + '|' + a.cityKey)) return;
            const r = load.get(tk) || 0;
            const gain = d - r;
            if (gain < MIN_GAP || r >= N) return;

            const sameSubj = info.subjects.find(function (x) { return key_(x) === key_(a.subject); });
            const same = sameSubj ? 1 : 0;
            // Rank: biggest load gap, then same subject, then non-Core receiver
            if (!best || gain > best.gain ||
                (gain === best.gain && (same > best.same || (same === best.same && isCore < best.isCore)))) {
              const subj = sameSubj ||
                info.subjects.find(function (x) { return taken.indexOf(key_(x)) < 0; }) ||
                info.subjects[0];
              best = { a: a, tk: tk, name: info.name, subject: subj, gain: gain, same: same, isCore: isCore };
            }
          });
        });
      });
      if (!best) break;

      const a = best.a;
      if (!origin.has(a)) origin.set(a, { teacher: a.teacher, subject: a.subject });
      load.set(a.teacherKey, (load.get(a.teacherKey) || 0) - 1);
      sload.set(a.teacherKey, (sload.get(a.teacherKey) || 0) - 1);
      load.set(best.tk, (load.get(best.tk) || 0) + 1);
      sload.set(best.tk, (sload.get(best.tk) || 0) + 1);
      a.teacherKey = best.tk; a.teacher = best.name; a.nameKey = key_(best.name); a.subject = best.subject;
      leveled++;
    }

    origin.forEach(function (o, a) {
      if (o.teacher === a.teacher && o.subject === a.subject) return;
      notes.push({ severity: 'TEACHER REASSIGNED', scope: a.school, city: a.city, section: a.section, subject: a.subject, teacher: a.teacher,
        reason: 'Special moved from ' + o.subject + ' (' + o.teacher + ') to ' + a.subject + ' (' + a.teacher + '), another Special teacher in ' +
          a.city + ', to even out total lesson load.',
        suggestion: 'Set ES_SPECIAL_POOL / MS_SPECIAL_POOL to \'class\' to forbid this. The input sheet was not changed.' });
    });

    // Spread per city and level, so you can see whether balancing worked
    spec.forEach(function (pool, pk) {
      let lo = Infinity, hi = -Infinity;
      pool.forEach(function (info, tk) { const l = load.get(tk) || 0; if (l < lo) lo = l; if (l > hi) hi = l; });
      if (lo === Infinity) return;
      const parts = pk.split('|');
      notes.push({ severity: 'LOAD SUMMARY', scope: parts[0], city: parts.slice(1).join('|'), section: '', subject: '', teacher: '',
        reason: 'Special teachers here carry between ' + lo + ' and ' + hi + ' total lessons.',
        suggestion: hi - lo > 1 ? 'Spread is still wide: the heavy teachers may have no Special to give, or the light ones are Core teachers or not mapped to this city.' : '' });
    });
    const out = cores.slice(), left = [];
    classes.forEach(function (c) {
      c.chosen.forEach(function (a) { out.push(a); });
      c.spare.forEach(function (s) { left.push(s); });
    });
    return { list: out, spares: left, notes: notes, leveled: leveled };
  }

  function prepare_(msRows, esRows, cfg, rng) {
    const msLoad = new Map();
    msRows.forEach(function (r) { msLoad.set(r.teacherKey, (msLoad.get(r.teacherKey) || 0) + 1); });
    const es = buildElementary_(esRows, cfg, rng, msLoad);
    const extra = new Map();
    es.list.forEach(function (a) { extra.set(a.teacherKey, (extra.get(a.teacherKey) || 0) + 1); });
    const ms = prepareMiddle_(msRows, cfg, rng, extra);

    const rel = relieveOverloads_(ms.list.concat(es.list), ms.spares.concat(es.spares), cfg);
    const list = rel.list, notes = rel.notes.slice();
    rel.spares.forEach(function (s) {
      notes.push({ severity: 'SPECIAL LIMIT', scope: s.school, city: s.city, section: s.section, subject: s.subject, teacher: s.teacher,
        reason: 'Not selected: each class takes exactly ' + cfg.SPECIALS_PER_CLASS + ' Specials. Chosen by teacher load across both levels.',
        suggestion: 'Input is unchanged. Remove or merge Special rows if a different pair is wanted.' });
    });
    const spCount = new Map();
    list.forEach(function (a) {
      if (a.school === 'ES' && a.type === 'Special') spCount.set(a.teacher, (spCount.get(a.teacher) || 0) + 1);
    });
    rel.spares.forEach(function (s) { if (s.school === 'ES' && !spCount.has(s.teacher)) spCount.set(s.teacher, 0); });
    notes.push({ severity: 'ES SPECIAL LOAD', scope: 'ES', city: '', section: '', subject: '', teacher: '',
      reason: 'Elementary Special lessons per teacher after balancing (' + rel.leveled + ' re-selection chain(s) applied): ' +
        Array.from(spCount.entries()).sort(function (x, y) { return y[1] - x[1] || x[0].localeCompare(y[0]); })
          .map(function (kv) { return kv[0] + ' ' + kv[1]; }).join(', ') + '.',
            suggestion: 'Specials are spread across every Special teacher in the same city (ES_SPECIAL_POOL), whatever their subject. A city with only one Special teacher cannot be spread; add another Special teacher row in ElementaryInputData.' });

    const tl = new Map();
    list.forEach(function (a) { tl.set(a.teacherKey, tl.get(a.teacherKey) || { ms: 0, es: 0, name: a.teacher }); tl.get(a.teacherKey)[a.school === 'MS' ? 'ms' : 'es']++; });
    list.forEach(function (a) { const t = tl.get(a.teacherKey); a.shared = t.ms > 0 && t.es > 0; });
    return { list: list, log: ms.log.concat(es.notes, es.issues, notes) };
  }

  /* ------------------------------------------------------------------ */
  /*  Model: bipartite multigraph  classes <-> teachers                 */
  /* ------------------------------------------------------------------ */

  function buildModel_(list, cfg) {
    const N = cfg.PERIODS, E = list.length;
    const classIdx = new Map(), teacherIdx = new Map();
    const classes = [], teacherNames = [], teacherKeys = [];
    const ci = new Int32Array(E), ti = new Int32Array(E), isCore = new Uint8Array(E), isElem = new Uint8Array(E);
    const msCoreEdges = [], esCoreEdges = [], groupMap = new Map(), poolSets = new Map();
    const poolKey = function (a) { return (cfg.TAKEOVER_SCOPE === 'any' ? '' : a.cityKey + '|') + a.grade + '|' + a.subject.toLowerCase(); };

    list.forEach(function (a, e) {
      let c = classIdx.get(a.classKey);
      if (c === undefined) {
        c = classes.length; classIdx.set(a.classKey, c);
        classes.push({ key: a.classKey, school: a.school, city: a.city, section: a.section, grade: a.grade, cores: [], specials: [] });
      }
      let t = teacherIdx.get(a.teacherKey);
      if (t === undefined) { t = teacherNames.length; teacherIdx.set(a.teacherKey, t); teacherNames.push(a.teacher); teacherKeys.push(a.teacherKey); }
      a.ei = e; a.ci = c; a.ti = t;
      ci[e] = c; ti[e] = t; isCore[e] = a.type === 'Core' ? 1 : 0; isElem[e] = a.school === 'ES' ? 1 : 0;
      (a.type === 'Core' ? classes[c].cores : classes[c].specials).push(a);
      if (a.type === 'Core' && a.school === 'ES') esCoreEdges.push(e);
      if (a.school === 'MS' && a.type === 'Core') {
        msCoreEdges.push(e);
        const gk = a.grade + '|' + a.subject;
        if (!groupMap.has(gk)) groupMap.set(gk, { grade: a.grade, subject: a.subject, edges: [] });
        groupMap.get(gk).edges.push(e);
        const pk = poolKey(a);
        if (!poolSets.has(pk)) poolSets.set(pk, new Set());
        poolSets.get(pk).add(t);
      }
    });

    // elementary alignment groups
    const nC = classes.length, nT = teacherNames.length;
    const egIdx = new Map(), egroups = [], classGroup = new Int32Array(nC).fill(-1), elemClasses = [];
    classes.forEach(function (c, i) {
      if (c.school !== 'ES') return;
      elemClasses.push(i);
      const gk = cfg.ALIGNMENT_SCOPE === 'city' ? key_(c.city) + '|' + c.grade : c.grade;
      let g = egIdx.get(gk);
      if (g === undefined) { g = egroups.length; egIdx.set(gk, g); egroups.push({ grade: c.grade, city: cfg.ALIGNMENT_SCOPE === 'city' ? c.city : '', classes: [] }); }
      egroups[g].classes.push(i); classGroup[i] = g;
    });
    let ubPairs = 0;
    egroups.forEach(function (g) { const n = g.classes.length; ubPairs += cfg.CORE_BLOCKS * n * (n - 1) / 2; });
        // elementary backup candidates: Core teachers of the SAME grade (and same city unless ES_BACKUP_SCOPE = 'district')
    const gradeCore = new Map();
    const gcKey = function (a) { return (cfg.ES_BACKUP_SCOPE === 'district' ? '' : a.cityKey + '|') + a.grade; };
    esCoreEdges.forEach(function (e) {
      const k = gcKey(list[e]);
      if (!gradeCore.has(k)) gradeCore.set(k, new Set());
      gradeCore.get(k).add(ti[e]);
    });

    // backup pools: MS = same grade+subject Core teachers; ES = Core teachers of the same grade group
    const EMPTY = [], pool = new Array(E);
    for (let e = 0; e < E; e++) {
      if (!isCore[e]) { pool[e] = EMPTY; continue; }
      if (isElem[e]) pool[e] = Array.from(gradeCore.get(gcKey(list[e]))).filter(function (t) { return t !== ti[e]; });
      else pool[e] = Array.from(poolSets.get(poolKey(list[e]))).filter(function (t) { return t !== ti[e]; });
    }

    const teacherLoadMS = new Int32Array(nT), teacherLoadES = new Int32Array(nT);
    for (let e = 0; e < E; e++) (isElem[e] ? teacherLoadES : teacherLoadMS)[ti[e]]++;

    const m = {
      N: N, E: E, nC: nC, nT: nT, minSync: cfg.MIN_SYNC_SIZE, cap: cfg.SPECIALS_PER_CLASS,
      list: list, classes: classes, teacherNames: teacherNames, teacherKeys: teacherKeys,
      ci: ci, ti: ti, isCore: isCore, isElem: isElem, msCoreEdges: msCoreEdges, esCoreEdges: esCoreEdges,
      coverEdges: msCoreEdges.concat(esCoreEdges), pool: pool,
      groups: Array.from(groupMap.values()), egroups: egroups, classGroup: classGroup, elemClasses: elemClasses,
      teacherLoadMS: teacherLoadMS, teacherLoadES: teacherLoadES,
      period: new Int8Array(E).fill(-1),
      cSlot: new Int32Array(nC * N).fill(-1), tSlot: new Int32Array(nT * N).fill(-1),
      stamp: new Int32Array(E), stampC: 0, queue: new Int32Array(Math.max(1, E)),
      isSync: new Uint8Array(E), match: new Int32Array(E).fill(-1), matched: new Uint8Array(E),
      uncov: new Int32Array(Math.max(1, E)), uncovN: 0,
      owner: new Int32Array(nT), vis: new Int32Array(nT), vs: 0,
      cnt: new Int32Array(N), bucket: [], gp: new Int32Array(Math.max(1, egroups.length * N)),
      maxPref: Math.max(1, E * (N - 1)), ubPairs: ubPairs, ubSync: 0, ubCov: 0, ubCovE: 0, ubSyncE: 0,
      ev: { unplacedCores: 0, unplacedSpecials: 0, sync: 0, take: 0, cov: 0, syncE: 0, takeE: 0, covE: 0, pairs: 0, pref: 0, score: 0 }
    };
    for (let p = 0; p < N; p++) m.bucket.push([]);
    computeBounds_(m);
    esCoreEdges.forEach(function (e) {
      const multi = egroups[classGroup[ci[e]]].classes.length >= 2;
      if (multi) m.ubSyncE++;
      if (multi || pool[e].length > 0) m.ubCovE++;
    });
    const dMid = 5 * m.ubCov + m.ubSync, dEl = 5 * m.ubCovE + m.ubSyncE + m.ubPairs;
    m.wMid = dMid > 0 ? cfg.WEIGHT_MIDDLE / dMid : 0;
    m.wEl = dEl > 0 ? cfg.WEIGHT_ELEMENTARY / dEl : 0;
    m.U = Math.max(1, dMid + dEl);
    return m;
  }

  /**
   * Exact upper bounds for the middle-school objective. Group with n sections, max teacher multiplicity mx:
   * synced <= n if 2*mx <= n, else 2*(n-mx). Cores with no alternative qualified teacher can only be covered by sync.
   */
  function computeBounds_(m) {
    let ubS = 0, deficit = 0;
    m.groups.forEach(function (g) {
      const n = g.edges.length, mult = new Map();
      let mx = 0, empty = 0;
      g.edges.forEach(function (e) {
        const c = (mult.get(m.ti[e]) || 0) + 1;
        mult.set(m.ti[e], c);
        if (c > mx) mx = c;
        if (m.pool[e].length === 0) empty++;
      });
      let ub;
      if (n < m.minSync) ub = 0; else if (m.minSync === 2) ub = (2 * mx <= n) ? n : 2 * (n - mx); else ub = n;
      g.ub = ub; g.distinct = mult.size; g.maxMult = mx; g.emptyPool = empty;
      ubS += ub; deficit += Math.max(0, empty - ub);
    });
    m.ubSync = ubS;
    m.ubCov = m.msCoreEdges.length - deficit;
  }

  /* ---- slot primitives ---- */
  function setEdge_(m, e, p) { m.period[e] = p; m.cSlot[m.ci[e] * m.N + p] = e; m.tSlot[m.ti[e] * m.N + p] = e; }
  function clearEdge_(m, e) {
    const p = m.period[e];
    if (p < 0) return;
    m.cSlot[m.ci[e] * m.N + p] = -1; m.tSlot[m.ti[e] * m.N + p] = -1; m.period[e] = -1;
  }
  function loadPeriods_(m, snap) {
    m.cSlot.fill(-1); m.tSlot.fill(-1); m.period.fill(-1);
    for (let e = 0; e < m.E; e++) if (snap[e] >= 0) setEdge_(m, e, snap[e]);
  }

  function kempeCollect_(m, e0, p, q) {
    const st = ++m.stampC, qu = m.queue, N = m.N;
    let head = 0, tail = 0;
    qu[tail++] = e0; m.stamp[e0] = st;
    while (head < tail) {
      const x = qu[head++], o = m.period[x] === p ? q : p;
      const n1 = m.cSlot[m.ci[x] * N + o];
      if (n1 >= 0 && m.stamp[n1] !== st) { m.stamp[n1] = st; qu[tail++] = n1; }
      const n2 = m.tSlot[m.ti[x] * N + o];
      if (n2 >= 0 && m.stamp[n2] !== st) { m.stamp[n2] = st; qu[tail++] = n2; }
    }
    return qu.slice(0, tail);
  }

  /** Swap periods p<->q on a chain. Applying it twice restores the state. */
  function flipChain_(m, chain, p, q) {
    const N = m.N;
    for (let i = 0; i < chain.length; i++) {
      const x = chain[i], o = m.period[x];
      m.cSlot[m.ci[x] * N + o] = -1; m.tSlot[m.ti[x] * N + o] = -1;
      m.period[x] = (o === p) ? q : p;
    }
    for (let i = 0; i < chain.length; i++) {
      const x = chain[i], n = m.period[x];
      m.cSlot[m.ci[x] * N + n] = x; m.tSlot[m.ti[x] * N + n] = x;
    }
  }

  /** Direct placement (Cores early, Specials late) or an alternating-path swap that frees a common period. */
  function placeEdge_(m, e, rng) {
    const N = m.N, c = m.ci[e], t = m.ti[e];
    const A = [], B = [], common = [];
    for (let p = 0; p < N; p++) {
      const cf = m.cSlot[c * N + p] < 0, tf = m.tSlot[t * N + p] < 0;
      if (cf) A.push(p);
      if (tf) B.push(p);
      if (cf && tf) common.push(p);
    }
    if (!A.length || !B.length) return false;
    if (common.length) {
      const p = (rng && rng() < 0.15) ? common[(rng() * common.length) | 0] : (m.isCore[e] ? common[0] : common[common.length - 1]);
      setEdge_(m, e, p);
      return true;
    }
    const pairs = [];
    A.forEach(function (a) { B.forEach(function (b) { pairs.push([a, b]); }); });
    const order = shuffle_(pairs, rng);
    const a = order[0][0], b = order[0][1];
    // a free at the class and used at the teacher: the chain from the teacher side can never reach the class
    flipChain_(m, kempeCollect_(m, m.tSlot[t * N + a], a, b), a, b);
    setEdge_(m, e, a);
    return true;
  }

  function placeWithEject_(m, e, rng, depth) {
    if (placeEdge_(m, e, rng)) return true;
    if (depth <= 0) return false;
    const N = m.N, c = m.ci[e], t = m.ti[e], cand = [];
    for (let p = 0; p < N; p++) {
      if (m.cSlot[c * N + p] >= 0) continue;
      const f = m.tSlot[t * N + p];
      if (f >= 0) cand.push([p, f]);
    }
    const tries = shuffle_(cand, rng).slice(0, 2), snap = new Int8Array(m.period);
    for (let i = 0; i < tries.length; i++) {
      clearEdge_(m, tries[i][1]); setEdge_(m, e, tries[i][0]);
      if (placeWithEject_(m, tries[i][1], rng, depth - 1)) return true;
      loadPeriods_(m, snap);
    }
    return false;
  }

  function initialPlacement_(m, cfg, rng) {
    const pressure = function (e) { return m.teacherLoadMS[m.ti[e]] + m.teacherLoadES[m.ti[e]]; };
    const co = [], sp = [];
    for (let e = 0; e < m.E; e++) (m.isCore[e] ? co : sp).push(e);
    const byPressure = function (arr) { return shuffle_(arr, rng).sort(function (x, y) { return pressure(y) - pressure(x); }); };
    // Cores first: if a teacher is overloaded it is a Special that stays open, never a Core.
    byPressure(co).concat(byPressure(sp)).forEach(function (e) { placeWithEject_(m, e, rng, cfg.EJECT_DEPTH); });
  }

  /* ------------------------------------------------------------------ */
  /*  Objective                                                         */
  /* ------------------------------------------------------------------ */

  function tryMatch_(m, e, p) {
    const pl = m.pool[e], N = m.N;
    for (let i = 0; i < pl.length; i++) {
      const t = pl[i];
      if (m.tSlot[t * N + p] >= 0 || m.vis[t] === m.vs) continue;
      m.vis[t] = m.vs;
      const o = m.owner[t];
      if (o < 0 || tryMatch_(m, o, p)) { m.owner[t] = e; m.matched[e] = 1; return true; }
    }
    return false;
  }

  /**
   * Middle: sync (>=2 sections of a grade/subject share a period) + backup (unsynced Core matched to a free
   * qualified teacher). Elementary: aligned (>=2 classes of a grade group have a Core block in that period) + backup
   * (unaligned Core matched to a free same-grade Core teacher) + alignment pairs. A backup teacher covers one class
   * per period; availability counts lessons of BOTH school levels.
   */
  function evaluate_(m, record) {
    const N = m.N, per = m.period, ev = m.ev, isSync = m.isSync, cnt = m.cnt;
    isSync.fill(0); m.matched.fill(0); m.uncovN = 0;
    if (record) m.match.fill(-1);

    let S = 0;
    for (let g = 0; g < m.groups.length; g++) {
      const ed = m.groups[g].edges;
      cnt.fill(0);
      for (let i = 0; i < ed.length; i++) { const p = per[ed[i]]; if (p >= 0) cnt[p]++; }
      for (let i = 0; i < ed.length; i++) { const e = ed[i], p = per[e]; if (p >= 0 && cnt[p] >= m.minSync) { isSync[e] = 1; S++; } }
    }

    m.gp.fill(0);
    for (let k = 0; k < m.elemClasses.length; k++) {
      const c = m.elemClasses[k], g = m.classGroup[c] * N;
      for (let p = 0; p < N; p++) { const s = m.cSlot[c * N + p]; if (s >= 0 && m.isCore[s]) m.gp[g + p]++; }
    }
    let pairs = 0;
    for (let i = 0; i < m.egroups.length * N; i++) { const n = m.gp[i]; pairs += n * (n - 1) / 2; }
    let SE = 0;
    for (let i = 0; i < m.esCoreEdges.length; i++) {
      const e = m.esCoreEdges[i], p = per[e];
      if (p >= 0 && m.gp[m.classGroup[m.ci[e]] * N + p] >= 2) { isSync[e] = 1; SE++; }
    }

    let pref = 0, unC = 0, unS = 0;
    for (let e = 0; e < m.E; e++) {
      const p = per[e];
      if (p < 0) { if (m.isCore[e]) unC++; else unS++; continue; }
      pref += m.isCore[e] ? N - 1 - p : p;
    }

    for (let p = 0; p < N; p++) m.bucket[p].length = 0;
    for (let i = 0; i < m.coverEdges.length; i++) {
      const e = m.coverEdges[i], p = per[e];
      if (p >= 0 && !isSync[e] && m.pool[e].length) m.bucket[p].push(e);
    }
    let T = 0, TE = 0;
    for (let p = 0; p < N; p++) {
      const b = m.bucket[p];
      if (!b.length) continue;
      m.owner.fill(-1);
      for (let i = 0; i < b.length; i++) { m.vs++; if (tryMatch_(m, b[i], p)) { if (m.isElem[b[i]]) TE++; else T++; } }
      for (let i = 0; i < b.length; i++) if (!m.matched[b[i]]) m.uncov[m.uncovN++] = b[i];
      if (record) for (let t = 0; t < m.nT; t++) if (m.owner[t] >= 0) m.match[m.owner[t]] = t;
    }

    ev.unplacedCores = unC; ev.unplacedSpecials = unS;
    ev.sync = S; ev.take = T; ev.cov = S + T;
    ev.syncE = SE; ev.takeE = TE; ev.covE = SE + TE;
    ev.pairs = pairs; ev.pref = pref;
    ev.score = m.wMid * (5 * ev.cov + S) + m.wEl * (5 * ev.covE + SE + pairs);
    return ev;
  }

  function copyEv_(ev) { return Object.assign({}, ev); }

  /** Lexicographic: completeness (Cores, then Specials), combined objective, then Core-early/Special-late. */
  function better_(x, y) {
    if (x.unplacedCores !== y.unplacedCores) return x.unplacedCores < y.unplacedCores;
    if (x.unplacedSpecials !== y.unplacedSpecials) return x.unplacedSpecials < y.unplacedSpecials;
    if (Math.abs(x.score - y.score) > 1e-12) return x.score > y.score;
    return x.pref > y.pref;
  }

  function energy_(m, ev) { return -1e6 * ev.unplacedCores - 3e5 * ev.unplacedSpecials + m.U * ev.score + 0.9 * ev.pref / m.maxPref; }

  /* ------------------------------------------------------------------ */
  /*  Search                                                            */
  /* ------------------------------------------------------------------ */

  function isCoreAt_(m, c, p) { const s = m.cSlot[c * m.N + p]; return s >= 0 && m.isCore[s] === 1; }

  function anneal_(m, cfg, rng, sliceMs, iterCap) {
    const N = m.N, t0 = Date.now();
    let curEv = copyEv_(evaluate_(m, false));
    let curE = energy_(m, curEv);
    let bestEv = copyEv_(curEv);
    const snap = new Int8Array(m.period);
    const eMulti = [], sMulti = [];
    m.egroups.forEach(function (g, i) { if (g.classes.length >= 2) eMulti.push(i); });
    m.groups.forEach(function (g, i) { if (g.edges.length >= 2) sMulti.push(i); });
    let T = cfg.SA_T_START, evals = 1, polish = false;

    const undo = function (applied) { for (let i = applied.length - 1; i >= 0; i--) flipChain_(m, applied[i].chain, applied[i].p, applied[i].q); };
    const tryFlip = function (applied, e, p, q) {
      const chain = kempeCollect_(m, e, p, q);
      flipChain_(m, chain, p, q); applied.push({ chain: chain, p: p, q: q });
      return true;
    };
    const t1 = cfg.SA_GROUP_PROB, t2 = t1 + cfg.SA_ALIGN_PROB, t3 = t2 + cfg.SA_SYNC_PROB, t4 = t3 + cfg.SA_COVERAGE_PROB;

    for (let it = 0; it < iterCap; it++) {
      if ((it & 63) === 0) {
        const el = Date.now() - t0;
        if (el >= sliceMs) break;
        const prog = Math.max(it / iterCap, el / sliceMs);
        T = cfg.SA_T_START * Math.pow(cfg.SA_T_END / cfg.SA_T_START, prog);
        polish = prog > 0.7;     // final phase: strict lexicographic hill-climb
      }

      if ((curEv.unplacedCores + curEv.unplacedSpecials) > 0 && rng() < cfg.SA_PLACE_PROB) {
        const un = [];
        for (let e = 0; e < m.E; e++) if (m.period[e] < 0) un.push(e);
        if (un.length && placeWithEject_(m, un[(rng() * un.length) | 0], rng, cfg.EJECT_DEPTH)) {
          curEv = copyEv_(evaluate_(m, false)); curE = energy_(m, curEv); evals++;
          if (better_(curEv, bestEv)) { bestEv = copyEv_(curEv); snap.set(m.period); }
        }
        continue;
      }

      const applied = [], r = rng();
      if (r < t1 && eMulti.length) {
        // elementary: swap periods p<->q in EVERY class of one grade (moves the grade's pattern together)
        const cl = m.egroups[eMulti[(rng() * eMulti.length) | 0]].classes;
        const p = (rng() * N) | 0;
        let q = (rng() * (N - 1)) | 0; if (q >= p) q++;
        for (let i = 0; i < cl.length; i++) { const e = m.cSlot[cl[i] * N + p]; if (e >= 0) tryFlip(applied, e, p, q); }
        if (!applied.length) continue;
      } else if (r < t2 && eMulti.length) {
        // elementary: make two classes of a grade share a core period
        const cl = m.egroups[eMulti[(rng() * eMulti.length) | 0]].classes;
        const i = (rng() * cl.length) | 0;
        let j = (rng() * (cl.length - 1)) | 0; if (j >= i) j++;
        let ca = cl[i], cb = cl[j];
        if (rng() < 0.5) { const tmp = ca; ca = cb; cb = tmp; }
        const pa = [], pb = [];
        for (let p = 0; p < N; p++) { const ka = isCoreAt_(m, ca, p), kb = isCoreAt_(m, cb, p); if (ka && !kb) pa.push(p); else if (kb && !ka) pb.push(p); }
        if (!pa.length || !pb.length) continue;
        const p = pa[(rng() * pa.length) | 0], q = pb[(rng() * pb.length) | 0], e = m.cSlot[cb * N + p];
        if (e < 0) continue;
        tryFlip(applied, e, p, q);
      } else if (r < t3 && sMulti.length) {
        // middle: put two sections of one grade/subject into the same period
        const ed = m.groups[sMulti[(rng() * sMulti.length) | 0]].edges;
        const i = (rng() * ed.length) | 0;
        let j = (rng() * (ed.length - 1)) | 0; if (j >= i) j++;
        const u = ed[i], v = ed[j];
        if (m.period[u] < 0 || m.period[v] < 0 || m.period[u] === m.period[v]) continue;
        if (rng() < 0.5) tryFlip(applied, u, m.period[u], m.period[v]); else tryFlip(applied, v, m.period[v], m.period[u]);
      } else if (r < t4 && m.uncovN > 0) {
        // both levels: uncovered Core -> push one qualified teacher out of that period so a backup becomes possible
        const u = m.uncov[(rng() * m.uncovN) | 0], pl = m.pool[u], pu = m.period[u];
        if (pu < 0 || !pl.length) continue;
        const x = m.tSlot[pl[(rng() * pl.length) | 0] * N + pu];
        if (x < 0) continue;
        let q = (rng() * (N - 1)) | 0; if (q >= pu) q++;
        tryFlip(applied, x, pu, q);
      } else {
        const e = (rng() * m.E) | 0;
        if (m.period[e] < 0) continue;
        let q = (rng() * (N - 1)) | 0; if (q >= m.period[e]) q++;
        tryFlip(applied, e, m.period[e], q);
      }

      const nev = evaluate_(m, false); evals++;
      const nE = energy_(m, nev), d = nE - curE;
      const accept = polish ? !better_(curEv, nev) : (d >= 0 || rng() < Math.exp(d / T));
      if (accept) {
        curE = nE; curEv = copyEv_(nev);
        if (better_(nev, bestEv)) { bestEv = copyEv_(nev); snap.set(m.period); }
      } else undo(applied);
    }
    loadPeriods_(m, snap);
    return evals;
  }

  function isProven_(m, ev) {
    return ev.unplacedCores === 0 && ev.unplacedSpecials === 0 && ev.cov === m.ubCov && ev.sync === m.ubSync &&
      ev.covE === m.ubCovE && ev.syncE === m.ubSyncE && ev.pairs === m.ubPairs;
  }

  function solve_(msRows, esRows, cfg) {
    const t0 = Date.now(), deadline = t0 + cfg.TIME_BUDGET_MS;
    const pressure = new Map();
    msRows.concat(esRows).forEach(function (r) { pressure.set(r.teacherKey, (pressure.get(r.teacherKey) || 0) + 1); });

    let best = null, stall = 0, evals = 0, restarts = 0;
    for (let r = 0; r < cfg.MAX_RESTARTS; r++) {
      if (r > 0 && Date.now() > deadline - 1500) break;
      const prepRng = r === 0 ? null : mulberry32_(cfg.RANDOM_SEED + r * 7919);
      const saRng = mulberry32_(cfg.RANDOM_SEED + 104729 * (r + 1));
      const prep = prepare_(msRows, esRows, cfg, prepRng, pressure);
      if (!prep.list.length) break;
      const m = buildModel_(prep.list, cfg);
      initialPlacement_(m, cfg, prepRng);
      const slice = Math.max(500, (deadline - Date.now()) / (cfg.MAX_RESTARTS - r));
      evals += anneal_(m, cfg, saRng, slice, Math.max(2000, cfg.SA_ITERS_PER_EDGE * m.E));
      // last relocation pass: try to seat any lesson still open by moving already placed ones
      for (let e = 0; e < m.E; e++) if (m.period[e] < 0) placeWithEject_(m, e, saRng, 12);
      restarts++;
      const ev = copyEv_(evaluate_(m, false));
      if (!best || better_(ev, best.ev)) { best = { m: m, prep: prep, ev: ev }; stall = 0; } else stall++;
      if (stall >= cfg.STALL_RESTARTS) break;
    }
    return finalizeResult_(best, { restarts: restarts, evals: evals, ms: Date.now() - t0 }, cfg);
  }

  function finalizeResult_(best, search, cfg) {
    if (!best) {
      return { classes: [], list: [], model: null, log: [], takeovers: [], esBackups: [], groupSummaries: [], masks: null, search: search, proven: false,
        stats: { unplaced: 0, openCells: 0, openMissing: 0, syncedCores: 0, takeoverCovered: 0, uncovered: [], coveredCores: 0,
                 syncedElem: 0, backupElem: 0, uncoveredE: [], esCores: 0, ubCovE: 0, ubSyncE: 0,
                 pairs: 0, ubPairs: 0, pct: 100, specialsLate: 0, specialsTotal: 0, msCores: 0 } };
    }
    const m = best.m, N = m.N;
    const ev = evaluate_(m, true);

    const takeovers = [], esBackups = [], uncovered = [], uncoveredE = [];
    let synced = 0, syncedE = 0;
    m.list.forEach(function (a) {
      const e = a.ei, p = m.period[e];
      a.period = p < 0 ? null : p;
      a.sync = false; a.takeoverTeacher = ''; a.takeoverFree = [];
      if (a.type !== 'Core' || p < 0) return;
      const isES = a.school === 'ES';
      if (m.isSync[e]) { a.sync = true; if (isES) syncedE++; else synced++; return; }
      a.takeoverFree = m.pool[e].filter(function (t) { return m.tSlot[t * N + p] < 0; }).map(function (t) { return m.teacherNames[t]; });
      const t = m.match[e];
      if (t >= 0) {
        a.takeoverTeacher = m.teacherNames[t];
        (isES ? esBackups : takeovers).push({ core: a, teacher: m.teacherNames[t], teacherKey: m.teacherKeys[t], period: p });
      } else {
        (isES ? uncoveredE : uncovered).push({ school: a.school, city: a.city, section: a.section, subject: a.subject, teacher: a.teacher,
          period: p + 1, poolSize: m.pool[e].length, grade: a.grade });
      }
    });

    const lateFrom = N - m.cap;
    let specialsLate = 0, specialsTotal = 0;
    m.list.forEach(function (a) { if (a.type !== 'Special') return; specialsTotal++; if (a.period !== null && a.period >= lateFrom) specialsLate++; });

    const masks = new Int32Array(m.nC);
    m.elemClasses.forEach(function (c) { for (let p = 0; p < N; p++) if (isCoreAt_(m, c, p)) masks[c] |= (1 << p); });
    const groupSummaries = m.egroups.map(function (g, gi) {
      const hist = [];
      let pairs = 0;
      for (let p = 0; p < N; p++) { const n = m.gp[gi * N + p]; hist.push(n); pairs += n * (n - 1) / 2; }
      const n = g.classes.length, maxPairs = cfg.CORE_BLOCKS * n * (n - 1) / 2, freq = new Map();
      g.classes.forEach(function (c) { freq.set(masks[c], (freq.get(masks[c]) || 0) + 1); });
      let modal = 0, modalN = -1;
      freq.forEach(function (cnt, mk) { if (cnt > modalN || (cnt === modalN && mk < modal)) { modal = mk; modalN = cnt; } });
      return { grade: g.grade, city: g.city, classes: g.classes, hist: hist, pairs: pairs, maxPairs: maxPairs, modalMask: modal, modalCount: modalN,
        cities: Array.from(new Set(g.classes.map(function (c) { return m.classes[c].city; }))).sort(),
        offPattern: g.classes.filter(function (c) { return masks[c] !== modal; }) };
    });

    const msClassCount = m.classes.filter(function (c) { return c.school === 'MS'; }).length;
    let missingCoreMappings = 0;
    m.classes.forEach(function (c) {
      if (c.school !== 'MS') return;
      const present = new Set(c.cores.map(function (a) { return a.subject; }));
      Object.keys(cfg.CORE_ALIASES).forEach(function (s) { if (!present.has(s)) missingCoreMappings++; });
    });

    // open cells = classes that have fewer than 6 mapped lessons + lessons that could not be seated (teacher overload)
    let openMissing = 0;
    m.classes.forEach(function (c) { openMissing += Math.max(0, N - c.cores.length - c.specials.length); });
    const unplaced = ev.unplacedCores + ev.unplacedSpecials;

    return {
      classes: m.classes, list: m.list, model: m, log: best.prep.log, takeovers: takeovers, esBackups: esBackups,
      groupSummaries: groupSummaries, masks: masks,
      search: search, proven: isProven_(m, ev), msClassCount: msClassCount, missingCoreMappings: missingCoreMappings,
      stats: {
        unplaced: unplaced, unplacedCores: ev.unplacedCores, unplacedSpecials: ev.unplacedSpecials,
        openMissing: openMissing, openCells: openMissing + unplaced,
        syncedCores: synced, takeoverCovered: takeovers.length, uncovered: uncovered, coveredCores: synced + takeovers.length,
        msCores: m.msCoreEdges.length, ubCov: m.ubCov, ubSync: m.ubSync,
        syncedElem: syncedE, backupElem: esBackups.length, uncoveredE: uncoveredE, esCores: m.esCoreEdges.length,
        ubCovE: m.ubCovE, ubSyncE: m.ubSyncE,
        pairs: ev.pairs, ubPairs: m.ubPairs, pct: m.ubPairs > 0 ? Math.round(1000 * ev.pairs / m.ubPairs) / 10 : 100,
        specialsLate: specialsLate, specialsTotal: specialsTotal
      }
    };
  }

  /* ------------------------------------------------------------------ */
  /*  Logs                                                              */
  /* ------------------------------------------------------------------ */

  function buildFeasibilityLog_(result, cfg) {
    const m = result.model, out = [];
    if (!m) return out;
    for (let t = 0; t < m.nT; t++) {
      const total = m.teacherLoadMS[t] + m.teacherLoadES[t];
      if (total > m.N) {
        out.push({ severity: 'INFEASIBLE: TEACHER OVERLOAD', scope: 'ALL', city: '', section: '', subject: '', teacher: m.teacherNames[t],
          reason: 'Teaches ' + m.teacherLoadMS[t] + ' middle-school + ' + m.teacherLoadES[t] + ' elementary lesson(s) = ' + total +
            ', but only ' + m.N + ' periods exist, even after every legal re-selection of Specials / Core blocks among rows mapped to those classes. ' +
            'No timetable can place all of them without double-booking.',
          suggestion: 'Remove or reassign at least ' + (total - m.N) + ' lesson(s) for this teacher (in whichever sheet is appropriate), or map another teacher to one of these classes.' });
      }
    }
    m.groups.forEach(function (g) {
      const n = g.edges.length;
      if (g.ub === 0) {
        out.push({ severity: 'INFEASIBLE: P2 STRUCTURAL', scope: 'MS', city: '', section: '', subject: g.subject, teacher: '',
          reason: 'Middle school Grade ' + g.grade + ' ' + g.subject + ': ' + n + ' section(s) taught by ' + g.distinct + ' distinct teacher(s). Two sections with different teachers cannot be synchronized.',
          suggestion: 'Backup coverage is the only option. Add a second teacher mapped to Grade ' + g.grade + ' ' + g.subject + '.' });
      } else if (g.ub < n) {
        out.push({ severity: 'P2 PARTIALLY CONSTRAINED', scope: 'MS', city: '', section: '', subject: g.subject, teacher: '',
          reason: 'Middle school Grade ' + g.grade + ' ' + g.subject + ': one teacher covers ' + g.maxMult + ' of ' + n + ' sections, so at most ' + g.ub + ' can ever be synchronized.',
          suggestion: 'Add another teacher for this grade/subject to lift the bound.' });
      }
    });
    return out;
  }

  function buildOptimizationLog_(result, cfg) {
    const m = result.model;
    if (!m) return [];
    const s = result.stats, out = [];
    out.push({ severity: s.openCells === 0 ? 'NO OPEN CELLS' : 'OPEN CELL SUMMARY', scope: 'ALL', city: '', section: '', subject: '', teacher: '',
      reason: s.openCells === 0
        ? 'Every class has all ' + m.N + ' periods filled (4 core + 2 special for elementary), no teacher is double-booked, and no teacher was substituted.'
        : s.openCells + ' open cell(s) = ' + s.openMissing + ' from classes with fewer than ' + m.N + ' mapped lessons (see MISSING rows) + ' +
          s.unplaced + ' from teachers with more than ' + m.N + ' lessons that no legal re-selection could relieve (see INFEASIBLE: TEACHER OVERLOAD and LESSON NOT PLACED rows). ' +
          'Filling them would require adding rows or reassigning lessons in the input, which this script never does.',
      suggestion: s.openCells === 0 ? '' : 'Fix the rows named in those findings and re-run.' });
    out.push({ severity: 'JOINT OPTIMIZATION', scope: 'ALL', city: '', section: '', subject: '', teacher: '',
      reason: 'Middle and elementary were scheduled together over one shared teacher pool (' + m.nT + ' teachers, ' + m.E + ' lessons). ' +
        'Weights: middle ' + cfg.WEIGHT_MIDDLE + ', elementary ' + cfg.WEIGHT_ELEMENTARY + '. ' +
        'Middle: ' + s.coveredCores + '/' + s.msCores + ' Cores covered (bound ' + s.ubCov + '), ' + s.syncedCores + ' synchronized (bound ' + s.ubSync + '), ' +
        s.takeoverCovered + ' backup-covered, ' + s.uncovered.length + ' uncovered. ' +
        'Elementary: ' + (s.syncedElem + s.backupElem) + '/' + s.esCores + ' Cores covered (bound ' + s.ubCovE + '), ' + s.syncedElem + ' aligned (bound ' + s.ubSyncE + '), ' +
        s.backupElem + ' backup-covered, ' + s.uncoveredE.length + ' uncovered; alignment pairs ' + s.pairs + '/' + s.ubPairs + ' (' + s.pct + '%); ' +
        'Specials in the last ' + m.cap + ' periods ' + s.specialsLate + '/' + s.specialsTotal + '. ' +
        'Restarts ' + result.search.restarts + ', evaluations ' + result.search.evals + ', ' + Math.round(result.search.ms / 1000) + 's.',
      suggestion: '' });
    out.push({ severity: result.proven ? 'OPTIMALITY PROVEN' : 'OPTIMALITY NOT PROVEN', scope: 'ALL', city: '', section: '', subject: '', teacher: '',
      reason: result.proven
        ? 'Every objective equals its mathematical upper bound; no schedule can score higher.'
        : 'Gaps to the bounds: middle covered ' + Math.max(0, s.ubCov - s.coveredCores) + ', middle synchronized ' + Math.max(0, s.ubSync - s.syncedCores) +
          ', elementary covered ' + Math.max(0, s.ubCovE - s.syncedElem - s.backupElem) + ', elementary aligned ' + Math.max(0, s.ubSyncE - s.syncedElem) +
          ', alignment pairs ' + Math.max(0, s.ubPairs - s.pairs) + '. The bounds ignore shared-teacher interactions, so some gap is usually unavoidable.',
      suggestion: result.proven ? '' : 'Raise WEIGHT_MIDDLE or WEIGHT_ELEMENTARY to favour a level, or add staff where the notices say so.' });
    return out;
  }

  function buildCoverageLog_(result) {
    const out = [];
    result.takeovers.forEach(function (x) {
      const a = x.core, others = a.takeoverFree.filter(function (n) { return n !== x.teacher; });
      out.push({ severity: 'BACKUP ASSIGNED', scope: 'MS', city: a.city, section: a.section, subject: a.subject, teacher: a.teacher,
        reason: 'Not synchronized (P' + (a.period + 1) + '). Designated backup: ' + x.teacher +
          (others.length ? ' (other free qualified teachers: ' + others.join(', ') + ')' : '') + '. A backup covers at most one class per period.',
        suggestion: 'Backup is a same-grade, same-subject Core teacher free in this period (free across BOTH school levels).' });
    });
    (result.esBackups || []).forEach(function (x) {
      const a = x.core, others = a.takeoverFree.filter(function (n) { return n !== x.teacher; });
      out.push({ severity: 'BACKUP ASSIGNED', scope: 'ES', city: a.city, section: a.section, subject: 'Core', teacher: a.teacher,
        reason: 'Not aligned (P' + (a.period + 1) + '). Designated backup: ' + x.teacher +
          (others.length ? ' (other free same-grade Core teachers: ' + others.join(', ') + ')' : '') + '. A backup covers at most one class per period.',
        suggestion: 'Backup is a same-grade Core teacher who has no lesson in this period (free across BOTH school levels).' });
    });
    result.stats.uncovered.concat(result.stats.uncoveredE).forEach(function (u) {
      out.push({ severity: 'CORE COVERAGE GAP', scope: u.school, city: u.city, section: u.section, subject: u.subject, teacher: u.teacher,
        reason: u.poolSize === 0
          ? 'Not synchronized (P' + u.period + ') and no other teacher is mapped to Grade ' + u.grade + (u.school === 'MS' ? ' ' + u.subject : ' Core') + ' in scope.'
          : 'Not synchronized (P' + u.period + '); all ' + u.poolSize + ' qualified teacher(s) are busy in P' + u.period + ' or already designated elsewhere.',
        suggestion: 'Add another teacher mapped to this grade, or lighten the load of a qualified teacher.' });
    });
    return out;
  }

  function buildRequirementGapLog_(result, cfg) {
    const out = [];
    const coreNames = Object.keys(cfg.CORE_ALIASES);
    result.classes.forEach(function (c) {
      if (c.school !== 'MS') return;
      const present = new Set(c.cores.map(function (a) { return a.subject; }));
      coreNames.forEach(function (subject) {
        if (!present.has(subject)) out.push({ severity: 'MISSING CORE MAPPING', scope: 'MS', city: c.city, section: c.section, subject: subject, teacher: '',
          reason: 'No eligible teacher mapping was available in this city, so this required Core could not be added.',
          suggestion: 'Add a teacher mapped to ' + subject + ' in this city, then re-run.' });
      });
      const missing = Math.max(0, cfg.SPECIALS_PER_CLASS - c.specials.length);
      for (let i = 0; i < missing; i++) {
        out.push({ severity: 'MISSING SPECIAL MAPPING', scope: 'MS', city: c.city, section: c.section, subject: '', teacher: '',
          reason: 'This class has only ' + c.specials.length + ' mapped Special assignment(s); exactly ' + cfg.SPECIALS_PER_CLASS + ' are required.',
          suggestion: 'Add another Special mapping for this class in ' + cfg.MIDDLE_INPUT_SHEET + '.' });
      }
    });
    return out;
  }

  function buildUnplacedLog_(result) {
    const out = [], m = result.model;
    if (!m) return out;
    result.list.forEach(function (a) {
      if (a.period !== null) return;
      out.push({ severity: 'LESSON NOT PLACED', scope: a.school, city: a.city, section: a.section, subject: a.subject, teacher: a.teacher,
        reason: a.teacher + ' has ' + m.teacherLoadMS[a.ti] + ' middle + ' + m.teacherLoadES[a.ti] + ' elementary lesson(s) = ' +
          (m.teacherLoadMS[a.ti] + m.teacherLoadES[a.ti]) + ' of ' + m.N + ' periods. This ' + a.type + ' lesson had no conflict-free period left, so its slot shows as OPEN.',
        suggestion: 'Reduce ' + a.teacher + '\'s total lessons (see INFEASIBLE: TEACHER OVERLOAD) and re-run.' });
    });
    return out;
  }

  function buildAlignmentLog_(result, cfg) {
    const m = result.model, out = [];
    if (!m || !m.egroups.length) return out;
    const N = m.N;
    result.groupSummaries.forEach(function (gs) {
      const pct = gs.maxPairs > 0 ? Math.round(1000 * gs.pairs / gs.maxPairs) / 10 : 100;
      out.push({ severity: 'ALIGNMENT SUMMARY', scope: 'ES', city: gs.city || gs.cities.join(', '), section: 'Grade ' + gs.grade, subject: '', teacher: '',
        reason: gs.classes.length + ' class(es). Aligned pairs ' + gs.pairs + '/' + gs.maxPairs + ' (' + pct + '%). Most common core pattern: ' +
          periodsText_(gs.modalMask, N) + ' (' + gs.modalCount + ' of ' + gs.classes.length + ' classes). Classes with a Core block per period: ' +
          gs.hist.map(function (n, p) { return 'P' + (p + 1) + '=' + n; }).join(', ') + '.',
        suggestion: '' });
      gs.offPattern.forEach(function (c) {
        const cls = m.classes[c];
        out.push({ severity: 'OFF-PATTERN CLASS', scope: 'ES', city: cls.city, section: cls.section, subject: '', teacher: '',
          reason: 'Core in ' + periodsText_(result.masks[c], N) + ' vs. grade pattern ' + periodsText_(gs.modalMask, N) + '. ' + explainOffPattern_(m, c, gs.modalMask),
          suggestion: 'Review the teachers named above; adding staff or moving their other commitments would allow alignment.' });
      });
    });
    return out;
  }

  function explainOffPattern_(m, c, modal) {
    const N = m.N, cls = m.classes[c], parts = [];
    const who = function (e) { const k = m.classes[m.ci[e]]; return schoolName_(k.school) + ' ' + k.city + ' ' + k.section; };
    cls.specials.forEach(function (a) {
      if (a.period === null || !(modal & (1 << a.period))) return;
      const blockers = [];
      for (let q = 0; q < N; q++) {
        if (modal & (1 << q)) continue;
        const occ = m.tSlot[a.ti * N + q];
        if (occ >= 0 && m.ci[occ] !== a.ci) blockers.push('P' + (q + 1) + ' (' + who(occ) + ')');
      }
      if (blockers.length) parts.push(a.subject + ' teacher ' + a.teacher + ' is also teaching ' + blockers.join(', '));
    });
    for (let p = 0; p < N; p++) {
      if (!(modal & (1 << p)) || isCoreAt_(m, c, p)) continue;
      const busy = [], seen = new Set();
      let all = cls.cores.length > 0;
      cls.cores.forEach(function (a) {
        if (seen.has(a.ti)) return;
        seen.add(a.ti);
        const occ = m.tSlot[a.ti * N + p];
        if (occ >= 0 && m.ci[occ] !== a.ci) busy.push(a.teacher + ' (' + who(occ) + ')'); else all = false;
      });
      if (all && busy.length) parts.push('in P' + (p + 1) + ' every core teacher is busy: ' + busy.join(', '));
    }
    return parts.length ? 'Direct blockers: ' + parts.join('; ') + '.' : 'No single direct blocker; the conflict comes from a chain of dependent teacher commitments.';
  }

  /**
   * Independent re-check. `integrity` = a hard rule would be broken (never written).
   * `incomplete` = lessons/classes missing because the DATA cannot be completed.
   */
  function validate_(classes, cfg, msRows, esRows) {
    const integrity = [], incomplete = [];
    const add = function (list, a, c, reason, suggestion) {
      const src = a || c || {};
      list.push({ severity: list === integrity ? 'BLOCKING' : 'INCOMPLETE', scope: src.school || 'ALL', city: src.city || '', section: src.section || '',
        subject: a ? a.subject : '', teacher: a ? a.teacher : '', reason: reason, suggestion: suggestion });
    };
    if (!classes.length) {
      incomplete.push({ severity: 'INCOMPLETE', scope: 'ALL', city: '', section: '', subject: '', teacher: '', reason: 'No classes were found to schedule.', suggestion: 'Add valid rows to the input sheets.' });
      return { integrity: integrity, incomplete: incomplete };
    }
    const mappedMS = new Set(msRows.map(function (r) { return r.cityKey + '|' + r.subject.toLowerCase() + '|' + r.teacherKey; }));
    const mappedES = new Set(esRows.map(function (r) { return r.classKey + '|' + r.teacherKey + '|' + (r.isCore ? 'c' : 's|' + key_(r.subject)); }));
    const mappedESCity = new Set(esRows.filter(function (r) { return !r.isCore; })
      .map(function (r) { return r.cityKey + '|' + r.teacherKey; }));
    const coreNames = Object.keys(cfg.CORE_ALIASES), teacherSlots = new Map();

    classes.forEach(function (c) {
      const all = c.cores.concat(c.specials), used = new Map();
      if (c.school === 'MS') {
        coreNames.forEach(function (s) { if (!c.cores.some(function (a) { return a.subject === s; })) add(incomplete, null, c, 'Required Core ' + s + ' is missing.', 'Add a qualified teacher mapping for this Core in the same city.'); });
      } else if (c.cores.length !== cfg.CORE_BLOCKS) {
        add(incomplete, null, c, 'Class has ' + c.cores.length + ' core block(s); exactly ' + cfg.CORE_BLOCKS + ' are required.', 'Fix the Core rows for this class.');
      }
      if (c.specials.length !== cfg.SPECIALS_PER_CLASS) add(incomplete, null, c, 'Class has ' + c.specials.length + ' Special(s); exactly ' + cfg.SPECIALS_PER_CLASS + ' are required.', 'Fix the Special rows for this class.');

      all.forEach(function (a) {
        if (a.period === null) { add(incomplete, a, c, 'Lesson has no scheduled period.', 'See the teacher overload findings.'); return; }
        if (!Number.isInteger(a.period) || a.period < 0 || a.period >= cfg.PERIODS) { add(integrity, a, c, 'Invalid period value.', 'Re-run.'); return; }
        if (used.has(a.period)) add(integrity, a, c, 'Class has two lessons in P' + (a.period + 1) + '.', 'Re-run.'); else used.set(a.period, a);
        const slot = a.teacherKey + '|' + a.period, other = teacherSlots.get(slot);
        if (other) add(integrity, a, c, 'Teacher is double-booked in P' + (a.period + 1) + ' with ' + schoolName_(other.school) + ' ' + other.city + ' ' + other.section + '.', 'Re-run.');
        else teacherSlots.set(slot, a);
        const ok = a.school === 'MS'
          ? mappedMS.has(a.cityKey + '|' + a.subject.toLowerCase() + '|' + a.teacherKey)
          : (mappedES.has(a.classKey + '|' + a.teacherKey + '|' + (a.type === 'Core' ? 'c' : 's|' + key_(a.subject))) ||
             (cfg.ES_SPECIAL_POOL === 'city' && a.type === 'Special' && mappedESCity.has(a.cityKey + '|' + a.teacherKey)));
        if (!ok) add(integrity, a, c, 'Teacher/subject is not mapped to this class in the input data.', 'Do not substitute teachers; check the data.');
      });
      const empty = [];
      for (let p = 0; p < cfg.PERIODS; p++) if (!used.has(p)) empty.push('P' + (p + 1));
      if (empty.length) add(incomplete, null, c, 'Schedule has open period(s): ' + empty.join(', ') + '.', 'Check the missing lessons and teacher overloads above.');
    });
    return { integrity: integrity, incomplete: incomplete };
  }

  /* ------------------------------------------------------------------ */
  /*  Sheets output                                                     */
  /* ------------------------------------------------------------------ */

  function getOrCreateSheet_(ss, name) { let s = ss.getSheetByName(name); if (!s) s = ss.insertSheet(name); return s; }

  function resetSheet_(sheet, rows, cols) {
    sheet.clear();
    const maxRows = sheet.getMaxRows(), maxCols = sheet.getMaxColumns();
    sheet.getRange(1, 1, maxRows, maxCols).breakApart();
    if (maxRows < rows) sheet.insertRowsAfter(maxRows, rows - maxRows);
    if (maxCols < cols) sheet.insertColumnsAfter(maxCols, cols - maxCols);
  }

  function writeSchedule_(sheet, classes, cfg, school) {
    const periods = cfg.PERIODS, width = periods + 1;
    const colors = { syncCore: '#c6efce', softCore: '#ffeb9c', backup: '#e1d5f0', special: '#ddebf7', empty: '#f2f2f2', open: '#f4cccc', band: '#1f3864', header: '#d9d9d9', white: '#ffffff' };
    const rows = [], backgrounds = [], fontColors = [], fontWeights = [], bandRows = [];
    const blankRow = function () { return new Array(width).fill(''); };
    const fillRow = function (c) { return new Array(width).fill(c); };
    const pushRow = function (r, bg, fc, fw) { rows.push(r); backgrounds.push(bg); fontColors.push(fc); fontWeights.push(fw); };

    let row = blankRow();
    row[0] = school === 'MS' ? 'MASTER DAILY SCHEDULE' : 'MASTER ELEMENTARY SCHEDULE';
    pushRow(row, fillRow(colors.white), fillRow('#000000'), fillRow('bold'));
    row = blankRow();
    row[0] = school === 'MS'
      ? 'Legend: green = Core synchronized (⇄) | purple = Core independent WITH a backup teacher (↺) | yellow = Core independent, no backup (see SchedulingErrors) | blue = Special | red = OPEN (cannot be filled, see errors) | * = teacher reassigned | + = Core mapping added by the engine | ◆ = teacher also teaches in the elementary school'
      : 'Legend: green = Core aligned with another same-grade class (⇄) | purple = Core not aligned WITH a backup teacher (↺) | yellow = Core not aligned, no backup | blue = Special | red = OPEN (cannot be filled, see errors) | ◆ = teacher also teaches in the middle school';
    pushRow(row, fillRow(colors.white), fillRow('#595959'), fillRow('normal'));
    pushRow(blankRow(), fillRow(colors.white), fillRow('#000000'), fillRow('normal'));

    const byCity = new Map();
    classes.forEach(function (c) { if (!byCity.has(c.city)) byCity.set(c.city, []); byCity.get(c.city).push(c); });
    const gradeNumber = function (g) { const n = parseInt(g, 10); return isNaN(n) ? 1e9 : n; };

    Array.from(byCity.keys()).sort().forEach(function (city) {
      row = blankRow(); row[0] = city;
      bandRows.push(rows.length + 1);
      pushRow(row, fillRow(colors.band), fillRow('#ffffff'), fillRow('bold'));
      row = blankRow(); row[0] = 'Class / Section';
      for (let p = 0; p < periods; p++) row[p + 1] = 'Period ' + (p + 1);
      pushRow(row, fillRow(colors.header), fillRow('#000000'), fillRow('bold'));

      byCity.get(city).sort(function (a, b) {
        return gradeNumber(a.grade) - gradeNumber(b.grade) || a.section.localeCompare(b.section, undefined, { numeric: true });
      }).forEach(function (c) {
        const classRow = blankRow(), bg = fillRow(colors.empty), placed = new Array(periods).fill(false);
        classRow[0] = c.section; bg[0] = colors.white;
        c.cores.concat(c.specials).forEach(function (a) {
          if (a.period === null) return;
          placed[a.period] = true;
          classRow[a.period + 1] = (a.sync ? '⇄ ' : '') + a.subject + '\n' + a.teacher +
            (a.autoAdded ? ' +' : (a.teacherKey !== a.origTeacherKey ? ' *' : '')) + (a.shared ? ' ◆' : '') +
            (a.type === 'Core' && !a.sync && a.takeoverTeacher ? '\n↺ backup: ' + a.takeoverTeacher : '');
          bg[a.period + 1] = a.type === 'Special' ? colors.special : (a.sync ? colors.syncCore : (a.takeoverTeacher ? colors.backup : colors.softCore));
        });
        for (let p = 0; p < periods; p++) if (!placed[p]) { classRow[p + 1] = '⚠ OPEN'; bg[p + 1] = colors.open; }
        const weight = fillRow('normal'); weight[0] = 'bold';
        pushRow(classRow, bg, fillRow('#000000'), weight);
      });
      pushRow(blankRow(), fillRow(colors.white), fillRow('#000000'), fillRow('normal'));
    });

    resetSheet_(sheet, rows.length, width);
    sheet.getRange(1, 1, rows.length, width).setValues(rows).setBackgrounds(backgrounds).setFontColors(fontColors).setFontWeights(fontWeights)
      .setWrap(true).setVerticalAlignment('middle');
    bandRows.forEach(function (r) { sheet.getRange(r, 1, 1, width).merge(); });
    sheet.setColumnWidth(1, 150);
    for (let col = 2; col <= width; col++) sheet.setColumnWidth(col, 140);
  }

  function writeErrors_(sheet, log) {
    const header = ['City', 'Class/Section', 'Subject', 'Teacher', 'Detailed Reason / Notice', 'Suggested Changes'];
    const data = [header].concat(log.map(function (e) {
      return [e.city || '', e.section || '', e.subject || '', e.teacher || '', '[' + (e.severity || 'NOTICE') + '] ' + (e.reason || ''), e.suggestion || ''];
    }));
    if (data.length === 1) data.push(['', '', '', '', '[NOTICE] Every class has its full six-period schedule.', '']);
    resetSheet_(sheet, data.length, 6);
    sheet.getRange(1, 1, data.length, 6).setValues(data).setVerticalAlignment('top');
    sheet.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#d9d9d9');
    sheet.getRange(2, 5, data.length - 1, 2).setWrap(true);
    [110, 120, 110, 140, 520, 520].forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });
    sheet.setFrozenRows(1);
  }
    /**
   * CoreSyncBackup: class-by-class schedule (middle + elementary). Every Core cell shows
   *   - "⇄ Synced with: <class – teacher>; ..."  (the other classes teaching that Core in the same period), or
   *   - "↺ Backup: <teacher>"                    (not synchronized, designated backup teacher), or
   *   - "⚠ No backup"                            (not synchronized and nobody free).
   * Specials show subject + teacher only.
   */
  function writeSyncBackupSchedule_(ss, result, cfg) {
    const m = result.model;
    if (!m) return;
    const N = cfg.PERIODS, width = N + 1;
    const C = { sync: '#c6efce', backup: '#e1d5f0', soft: '#ffeb9c', special: '#ddebf7', empty: '#f2f2f2',
                open: '#f4cccc', school: '#0b1f3a', band: '#1f3864', header: '#d9d9d9', white: '#ffffff' };

    // edge -> middle-school group index
    const groupOf = new Map();
    m.groups.forEach(function (g, gi) { g.edges.forEach(function (e) { groupOf.set(e, gi); }); });

    // other lessons that make this Core "synchronized" (same period)
    const partnersOf = function (a) {
      const out = [], p = a.period;
      if (p === null) return out;
      if (a.school === 'MS') {
        const gi = groupOf.get(a.ei);
        if (gi === undefined) return out;
        m.groups[gi].edges.forEach(function (e) { if (e !== a.ei && m.period[e] === p) out.push(m.list[e]); });
      } else {
        const gi = m.classGroup[a.ci];
        if (gi < 0) return out;
        m.egroups[gi].classes.forEach(function (c) {
          if (c === a.ci) return;
          const s = m.cSlot[c * N + p];
          if (s >= 0 && m.isCore[s]) out.push(m.list[s]);
        });
      }
      return out;
    };
    const partnerText = function (a, p) {
      return p.section + (p.city !== a.city ? ' (' + p.city + ')' : '') + ' – ' + p.teacher;
    };

    const rows = [], bgs = [], fcs = [], fws = [], schoolRows = [], bandRows = [];
    const blank = function () { return new Array(width).fill(''); };
    const fill = function (v) { return new Array(width).fill(v); };
    const push = function (r, bg, fc, fw) { rows.push(r); bgs.push(bg); fcs.push(fc); fws.push(fw); };

    let row = blank();
    row[0] = 'CORE SYNCHRONIZATION & BACKUP SCHEDULE';
    push(row, fill(C.white), fill('#000000'), fill('bold'));
    row = blank();
    row[0] = 'Legend: green = Core synchronized (⇄ lists the classes it is synchronized with) | purple = not synchronized, backup teacher named (↺) | yellow = not synchronized, NO backup | blue = Special | red = OPEN';
    push(row, fill(C.white), fill('#595959'), fill('normal'));
    push(blank(), fill(C.white), fill('#000000'), fill('normal'));

    const gradeNumber = function (g) { const n = parseInt(g, 10); return isNaN(n) ? 1e9 : n; };

    ['MS', 'ES'].forEach(function (school) {
      const cls = result.classes.filter(function (c) { return c.school === school; });
      if (!cls.length) return;
      row = blank(); row[0] = school === 'MS' ? 'MIDDLE SCHOOL' : 'ELEMENTARY SCHOOL';
      schoolRows.push(rows.length + 1);
      push(row, fill(C.school), fill('#ffffff'), fill('bold'));

      const byCity = new Map();
      cls.forEach(function (c) { if (!byCity.has(c.city)) byCity.set(c.city, []); byCity.get(c.city).push(c); });

      Array.from(byCity.keys()).sort().forEach(function (city) {
        row = blank(); row[0] = city;
        bandRows.push(rows.length + 1);
        push(row, fill(C.band), fill('#ffffff'), fill('bold'));
        row = blank(); row[0] = 'Class / Section';
        for (let p = 0; p < N; p++) row[p + 1] = 'Period ' + (p + 1);
        push(row, fill(C.header), fill('#000000'), fill('bold'));

        byCity.get(city).sort(function (a, b) {
          return gradeNumber(a.grade) - gradeNumber(b.grade) || a.section.localeCompare(b.section, undefined, { numeric: true });
        }).forEach(function (c) {
          const cr = blank(), bg = fill(C.empty), placed = new Array(N).fill(false);
          cr[0] = c.section; bg[0] = C.white;
          c.cores.concat(c.specials).forEach(function (a) {
            if (a.period === null) return;
            placed[a.period] = true;
            let txt = a.subject + '\n' + a.teacher;
            if (a.type === 'Special') {
              bg[a.period + 1] = C.special;
            } else if (a.sync) {
              const ps = partnersOf(a);
              txt += '\n⇄ Synced with: ' + (ps.length ? ps.map(function (p) { return partnerText(a, p); }).join('; ') : '(partner not found)');
              bg[a.period + 1] = C.sync;
            } else if (a.takeoverTeacher) {
              txt += '\n↺ Backup: ' + a.takeoverTeacher + (a.school === 'ES' ? ' (Grade ' + a.grade + ' Core)' : '');
              bg[a.period + 1] = C.backup;
            } else {
              txt += '\n⚠ No backup' + (a.takeoverFree && a.takeoverFree.length ? '' : ' available');
              bg[a.period + 1] = C.soft;
            }
            cr[a.period + 1] = txt;
          });
          for (let p = 0; p < N; p++) if (!placed[p]) { cr[p + 1] = '⚠ OPEN'; bg[p + 1] = C.open; }
          const fw = fill('normal'); fw[0] = 'bold';
          push(cr, bg, fill('#000000'), fw);
        });
        push(blank(), fill(C.white), fill('#000000'), fill('normal'));
      });
    });

    const sheet = getOrCreateSheet_(ss, cfg.SYNC_BACKUP_SHEET);
    resetSheet_(sheet, rows.length, width);
    sheet.getRange(1, 1, rows.length, width).setValues(rows).setBackgrounds(bgs).setFontColors(fcs).setFontWeights(fws)
      .setWrap(true).setVerticalAlignment('middle');
    sheet.setColumnWidth(1, 150);
    for (let col = 2; col <= width; col++) sheet.setColumnWidth(col, 210);
    sheet.setFrozenColumns(1);
  }

  /**
   * TeacherDaySchedule : one row per teacher, Period 1..6, BOTH school levels (tagged MS / ES).
   */
  function writeTeacherSchedules_(ss, result, inputRows, cfg) {
    const N = cfg.PERIODS;
    const C = { sync: '#c6efce', core: '#ffeb9c', special: '#ddebf7', free: '#f2f2f2', duty: '#e1d5f0', white: '#ffffff', header: '#d9d9d9' };
    const teachers = new Map();
    const ensure = function (key, name) {
      if (!teachers.has(key)) teachers.set(key, { name: name, cells: new Array(N).fill(null), duty: new Array(N).fill(null), cities: new Set(), teaching: 0 });
      return teachers.get(key);
    };
    inputRows.forEach(function (r) { ensure(r.teacherKey, r.teacher).cities.add(r.city); });
    result.classes.forEach(function (c) {
      c.cores.concat(c.specials).forEach(function (a) {
        if (a.period === null) return;
        const t = ensure(a.teacherKey, a.teacher);
        t.cells[a.period] = a; t.cities.add(a.city); t.teaching++;
      });
    });
    result.takeovers.concat(result.esBackups || []).forEach(function (x) { ensure(x.teacherKey, x.teacher).duty[x.period] = x.core; });

    const list = Array.from(teachers.values()).sort(function (a, b) { return a.name.localeCompare(b.name); });
    const bgOf = function (a) { return a.type === 'Special' ? C.special : (a.sync ? C.sync : C.core); };
    const sch = function (a) { return a.school === 'MS' ? 'MS' : 'ES'; };

    const width = 4 + N, rows = [], bgs = [], weights = [];
    const blank = function () { return new Array(width).fill(''); };
    const fill = function (c) { return new Array(width).fill(c); };
    let r = blank(); r[0] = 'TEACHER DAY SCHEDULE (middle school MS + elementary ES, one shared timetable)';
    rows.push(r); bgs.push(fill(C.white)); weights.push(fill('bold'));
    r = blank(); r[0] = 'Legend: green = Core synchronized/aligned (⇄) | yellow = Core | blue = Special | grey = FREE | purple = FREE but designated backup for another class';
    rows.push(r); bgs.push(fill(C.white)); weights.push(fill('normal'));
    r = ['Teacher', 'City(ies)', 'Periods Teaching', 'Free Periods'];
    for (let p = 0; p < N; p++) r.push('Period ' + (p + 1));
    rows.push(r); bgs.push(fill(C.header)); weights.push(fill('bold'));

    list.forEach(function (t) {
      const row = [t.name, Array.from(t.cities).sort().join(', '), t.teaching, N - t.teaching], bg = fill(C.white);
      for (let p = 0; p < N; p++) {
        const a = t.cells[p], d = t.duty[p];
        if (a) { row.push((a.sync ? '⇄ ' : '') + '[' + sch(a) + '] ' + a.section + ' — ' + a.city + '\n' + a.subject + (a.type === 'Special' ? ' (Special)' : '')); bg[4 + p] = bgOf(a); }
        else if (d) { row.push('FREE\n↺ backup: ' + d.section + ' — ' + d.city + ', ' + d.subject); bg[4 + p] = C.duty; }
        else { row.push('FREE'); bg[4 + p] = C.free; }
      }
      rows.push(row); bgs.push(bg);
      const w = fill('normal'); w[0] = 'bold'; weights.push(w);
    });

    const s1 = getOrCreateSheet_(ss, cfg.TEACHER_SHEET);
    resetSheet_(s1, rows.length, width);
    s1.getRange(1, 1, rows.length, width).setValues(rows).setBackgrounds(bgs).setFontWeights(weights).setWrap(true).setVerticalAlignment('middle');
    s1.setColumnWidth(1, 160); s1.setColumnWidth(2, 130); s1.setColumnWidth(3, 90); s1.setColumnWidth(4, 80);
    for (let c = 5; c <= width; c++) s1.setColumnWidth(c, 160);
    s1.setFrozenRows(3); s1.setFrozenColumns(1);
  }

  return {
    generate: generate,
    CONFIG: CONFIG,
    _test: { parseMiddleInput_: parseMiddleInput_, parseElementaryInput_: parseElementaryInput_, solve_: solve_, validate_: validate_,
             buildFeasibilityLog_: buildFeasibilityLog_, buildAlignmentLog_: buildAlignmentLog_, buildOptimizationLog_: buildOptimizationLog_ }
  };
})();

/** Run this: builds the middle-school AND elementary schedules together. */
function generateAllSchedules() {
  JointScheduler.generate();
}

/** Optional: call from your existing onOpen():  addJointMenu(); */
function addJointMenu() {
  SpreadsheetApp.getUi().createMenu('Scheduler')
    .addItem('Generate ALL schedules (middle + elementary)', 'generateAllSchedules')
    .addToUi();
}



