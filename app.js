(function () {
  'use strict';

  /* ═══════════ State ═══════════ */
  var DEFAULT_PARTS = [
    { id: 'S', name: 'ソプラノ', color: '#f5a5b9', pattern: 'solid' },
    { id: 'A', name: 'アルト',   color: '#f5d66f', pattern: 'solid' },
    { id: 'T', name: 'テノール', color: '#8fd3e7', pattern: 'solid' },
    { id: 'B', name: 'ベース',   color: '#a8d782', pattern: 'solid' }
  ];

  var parts = JSON.parse(JSON.stringify(DEFAULT_PARTS));
  // 自動配置時のパート順（下手 → 上手）。通常はSATB順だが、SBTAなど自由に変更できる。
  var autoPartOrder = DEFAULT_PARTS.map(function (p) { return p.id; });
  var importedMemberPartOrder = []; // v66: member Excel sheet order / generated output order
  var members = {};       // keyed by part id; v55: each member also has hidden memberId + optional nickname
  var grid = [];
  var selectedCells = [];
  // v1.4: 操作モードは端末の画面状態だけで、共有JSONには保存しない。
  var cellMode = 'select';
  var swapPending = null;
  var swapDrag = null;
  var patterns = [];
  var currentPattern = -1;
  var activeSwatch = '';
  var editingPartId = null; // part id being edited, null = add mode
  var isDragging = false;   // mouse drag selection state
  var dragButton = null;     // 0=primary button (mouse/touchpad press)
  var didDragSelection = false;
  var mouseDownCellWasSelected = false; // v67 fix: distinguish click-to-select from click-to-deselect
  var deletedPartHistory = []; // removed parts can be restored, including their previous cells
  var undoHistory = [];
  var MAX_UNDO = 30;
  var isRestoringUndo = false;
  // 曲別声部は基本所属パートとは完全に分離した追加情報。
  var songVoiceData = { songs: [], activeSongId: null, showOnStage: false };
  var patternNameDirty = false;
  // v57: 保存済みパターン表示中のメンバー差し替え事故を防ぐため、選択ファイルを確認ダイアログ中だけ保持。
  var pendingMemberFile = null;
  var webRestoreEpoch = 0;
  function webMayApply(epoch){return epoch===webRestoreEpoch&&(!window.StageCloud||window.StageCloud.canEdit());}

  /* ═══════════ DOM refs ═══════════ */
  const $ = id => document.getElementById(id);

  /* ═══════════ Init ═══════════ */
  function init() {
    rebuildPartSelect();
    renderAutoPartOrder();
    renderColumnInputs();
    renderPalette();
    updateMemberCounts();

    // 01 Members
    $('memberFile').addEventListener('change', handleMemberFile);
    $('memberLoadNewSheet').addEventListener('click', function(){ resolveProtectedMemberLoad('new'); });
    $('memberLoadCurrent').addEventListener('click', function(){ resolveProtectedMemberLoad('current'); });
    $('memberLoadCancel').addEventListener('click', function(){ resolveProtectedMemberLoad('cancel'); });
    $('memberLoadProtectModal').addEventListener('click', function(e){ if(e.target === $('memberLoadProtectModal')) resolveProtectedMemberLoad('cancel'); });

    // 02 Layout
    $('columnCount').addEventListener('change', function () { renderColumnInputs(); autoBalanceColumnCounts(); });
    $('columnCount').addEventListener('input', function () { renderColumnInputs(); autoBalanceColumnCounts(); });
    $('flatFirst').addEventListener('change', renderColumnInputs);
    $('seatAlignment').addEventListener('change', function () { renderStage(); updateSaveStateBadge(); });
    $('copyFirstCount').addEventListener('click', copyFirst);
    $('buildGrid').addEventListener('click', buildStageGrid);

    // 03 Parts
    $('applyPart').addEventListener('click', applyPartToSelection);
    $('addCustomPart').addEventListener('click', handleAddOrUpdatePart);
    $('clearSelectedCells').addEventListener('click', handleClearSelectedCells);
    $('deselectAllCells').addEventListener('click', handleDeselectAllCells);
    $('restorePart').addEventListener('click', handleRestorePart);
    $('partSelect').addEventListener('change', syncPartPatternUI);

    // 04 Placement & Export
    $('autoPlace').addEventListener('click', handleAutoPlace);
    $('randomPlace').addEventListener('click', handleRandomPlace);
    $('exportXlsx').addEventListener('click', handleExportXlsx);
    $('exportPdf').addEventListener('click', handleExportPdf);
    $('exportPng').addEventListener('click', handleExportPng);
    $('undoButton').addEventListener('click', undoLast);
    initCellSwapControls();
    $('songVoiceButton').addEventListener('click', openSongVoiceModal);
    $('songVoiceClose').addEventListener('click', closeSongVoiceModal);
    $('songVoiceModal').addEventListener('click', function(e){ if(e.target === $('songVoiceModal')) closeSongVoiceModal(); });

    // Header
    $('savePattern').addEventListener('click', handleSavePattern);
    $('exportProject').addEventListener('click', function(){if(window.StageCloud)window.StageCloud.exportFromToolbar();else handleExportProject();});
    $('importProject').addEventListener('change', handleImportProject);
    $('clearPattern').addEventListener('click', handleClearPattern);
    $('resetAll').addEventListener('click', handleResetAll);

    // Stage head
    $('newPattern').addEventListener('click', handleNewPattern);
    $('reusePattern').addEventListener('click', handleReusePattern);
    $('addPattern').addEventListener('click', handleAddPattern);
    $('overwritePattern').addEventListener('click', handleOverwritePattern);
    $('exportAll').addEventListener('click', handleExportAll);
    $('exportAllOneSheet').addEventListener('click', handleExportAllOneSheet);
    $('patternName').addEventListener('input', function () {
      patternNameDirty = true;
      var linked=getActiveSong();
      if(linked && linked.linkPatternName){ linked.name=this.value; }
      updateSaveStateBadge();
    });

    initMemberBuilder();
    loadSavedState();
  }

  /* ═══════════ 01 Member File ═══════════ */
  function handleMemberFile(e) {
    var file = e.target.files[0];
    if (!file) return;
    // 同じファイルをキャンセル後にもう一度選べるよう、選択値はすぐ空にする。
    e.target.value = '';

    // 保存済みパターンを表示中なら、無警告でそのメンバー表を書き換えない。
    if (currentPattern >= 0 && patterns[currentPattern]) {
      pendingMemberFile = file;
      var name = patterns[currentPattern].name || $('patternName').value || '現在の配置';
      $('memberLoadProtectText').textContent = '現在、保存済みの「' + name + '」を表示しています。新しいメンバー一覧を読み込むと、この配置のメンバー情報・パート構成が変更されます。';
      $('memberLoadProtectModal').style.display = 'flex';
      return;
    }
    readMemberFile(file);
  }

  function resolveProtectedMemberLoad(action) {
    var file = pendingMemberFile;
    pendingMemberFile = null;
    $('memberLoadProtectModal').style.display = 'none';
    if (!file || action === 'cancel') {
      if (action === 'cancel') toast('メンバー一覧の読み込みをキャンセルしました');
      return;
    }

    if (action === 'new') {
      // 現在の保存済みパターンを先に確定し、同じ会場レイアウトの空シートへ切り離してから読む。
      saveCurrentPatternState();
      var inputs = $('columnInputs').querySelectorAll('.col-count');
      if (inputs.length === 0) { toast('先に会場レイアウトを設定してください'); return; }
      grid = [];
      for (var i = 0; i < inputs.length; i++) {
        var count = parseInt(inputs[i].value) || 8;
        var row = [];
        for (var j = 0; j < count; j++) row.push({ part: '', name: '' });
        grid.push(row);
      }
      detachWorkingPattern('配置パターン ' + (patterns.length + 1));
      readMemberFile(file);
      return;
    }

    // ユーザーが明示的に「現在の配置に読み込む」を選んだ場合だけ差し替える。
    readMemberFile(file);
  }

  function readMemberFile(file) {
    $('fileName').textContent = file.name;
    $('memberStatus').textContent = '読み込み中…';

    var reader = new FileReader(), epoch = webRestoreEpoch;
    reader.onload = function (evt) {
      if(!webMayApply(epoch))return;
      try {
        var data = new Uint8Array(evt.target.result);
        var wb = XLSX.read(data, { type: 'array' });

        members = {};
        parts.forEach(function (p) { members[p.id] = []; });
        importedMemberPartOrder = [];

        if (file.name.toLowerCase().endsWith('.csv')) {
          parseCsv(wb);
        } else {
          parseExcel(wb);
        }

        syncPartsToLoadedMembers();
        applyImportedMemberPartOrder();
        ensureMemberIdentities(members);
        computeDisplayNames();
        songVoiceData = migrateLegacyVoiceAssignments(songVoiceData);
        if (currentPattern >= 0 && patterns[currentPattern]) patterns[currentPattern].songVoiceData = JSON.parse(JSON.stringify(songVoiceData));
        updateMemberCounts();
        renderColumnInputs();
        autoBalanceColumnCounts();
        var total = Object.values(members).flat().length;
        $('memberStatus').textContent = '読み込み完了: ' + total + '名';
        toast('メンバーを読み込みました (' + total + '名)');
      } catch (err) {
        $('memberStatus').textContent = 'エラー: ' + err.message;
        console.error(err);
      }
    };
    reader.readAsArrayBuffer(file);
  }

  // 新しいメンバー一覧に存在しないパートを自動的に取り除く。
  // これは手動の「パート削除」とは別扱いなので、削除パート復元履歴には入れない。
  function syncPartsToLoadedMembers() {
    var presentIds = Object.keys(members).filter(function (id) {
      return Array.isArray(members[id]) && members[id].length > 0;
    });
    var presentSet = {};
    presentIds.forEach(function (id) { presentSet[id] = true; });

    var removedIds = parts.filter(function (p) { return !presentSet[p.id]; })
                          .map(function (p) { return p.id; });
    if (!removedIds.length) {
      rebuildPartSelect();
      renderPalette();
      renderAutoPartOrder();
      pruneDeletedPartHistory();
      return;
    }
    var removedSet = {};
    removedIds.forEach(function (id) { removedSet[id] = true; });

    parts = parts.filter(function (p) { return presentSet[p.id]; });
    autoPartOrder = (autoPartOrder || []).filter(function (id) { return presentSet[id]; });
    removedIds.forEach(function (id) { delete members[id]; });

    // If an existing stage still contains a part that vanished from the newly loaded
    // roster, clear that seat's obsolete part/name assignment rather than keeping a
    // hidden, unusable part on the stage.
    grid.forEach(function (row) {
      row.forEach(function (c) {
        if (c && removedSet[c.part]) {
          c.part = '';
          c.name = '';
          c.memberKey = '';
        }
      });
    });

    if (removedSet[activeSwatch]) activeSwatch = '';
    if (removedSet[editingPartId]) cancelEdit();
    pruneDeletedPartHistory();
    rebuildPartSelect();
    renderPalette();
    renderAutoPartOrder();
    renderStage();
  }

  // 読み込んだExcelのシート順（メンバー一覧作成画面では「Excelシートの出力順」）を、
  // 「色とパート」と「自動配置のパート順」の初期順として引き継ぐ。
  function applyImportedMemberPartOrder() {
    var present = parts.filter(function (p) { return members[p.id] && members[p.id].length > 0; });
    if (!present.length) return;
    var byId = {};
    present.forEach(function (p) { byId[p.id] = p; });
    var orderedIds = [];
    (importedMemberPartOrder || []).forEach(function (id) {
      if (byId[id] && orderedIds.indexOf(id) < 0) orderedIds.push(id);
    });
    present.forEach(function (p) { if (orderedIds.indexOf(p.id) < 0) orderedIds.push(p.id); });
    parts = orderedIds.map(function (id) { return byId[id]; }).filter(Boolean);
    autoPartOrder = orderedIds.slice();
    rebuildPartSelect();
    renderPalette();
    renderAutoPartOrder();
  }

  // メンバー表に登場するSATB以外のパートを自動的に追加する。
  // これにより、例えば Excel に S / A / T / B / M の5シートがあれば、
  // Mを「色とパート」で先に手作業追加しなくても、そのまま読み込める。
  function ensureImportedPart(partId, displayName) {
    var id = String(partId == null ? '' : partId).trim();
    if (!id) return '';
    var existing = parts.find(function (p) { return p.id === id; });
    if (existing) {
      if (!members[id]) members[id] = [];
      return id;
    }
    // S/A/T/B are the basic parts. If one of them was previously deleted and
    // is then encountered again while importing a member file, restore its
    // original standard definition instead of assigning a custom-part color.
    var basic = DEFAULT_PARTS.find(function (p) { return p.id === id.toUpperCase(); });
    if (basic) {
      var restoredBasic = JSON.parse(JSON.stringify(basic));
      parts.push(restoredBasic);
      members[restoredBasic.id] = [];
      if (autoPartOrder.indexOf(restoredBasic.id) < 0) autoPartOrder.push(restoredBasic.id);
      return restoredBasic.id;
    }

    var paletteColors = ['#c5b5e8', '#f4b183', '#d9ead3', '#b4c7e7', '#f9cb9c', '#d5a6bd'];
    var color = paletteColors[parts.length % paletteColors.length];
    parts.push({ id: id, name: displayName || id, color: color, pattern: 'solid' });
    members[id] = [];
    if (autoPartOrder.indexOf(id) < 0) autoPartOrder.push(id);
    return id;
  }

  function isMemberSheet(rows) {
    if (!rows || !rows.length) return false;
    var header = (rows[0] || []).map(function (v) { return String(v == null ? '' : v).trim(); });
    return header.some(function (v) { return v === '名前' || v === '氏名' || v.toLowerCase() === 'name'; }) &&
           header.some(function (v) { return v === 'パート' || v.toLowerCase() === 'part'; });
  }

  function parseExcel(wb) {
    var partIds = parts.map(function (p) { return p.id; });
    var importedAny = false;

    for (var si = 0; si < wb.SheetNames.length; si++) {
      var sheetName = wb.SheetNames[si];
      var sheet = wb.Sheets[sheetName];
      var rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });
      var rawPart = sheetName.trim();
      var normalizedPart = rawPart.toUpperCase();

      // SATBは従来どおり。SATB以外でも「名前・パート」形式のシートなら
      // シート名をパートIDとして自動追加して読み込む。
      var isKnownPart = partIds.indexOf(normalizedPart) >= 0 || partIds.indexOf(rawPart) >= 0;
      if (!isKnownPart && !isMemberSheet(rows)) continue;

      var part = partIds.indexOf(normalizedPart) >= 0 ? normalizedPart :
                 (partIds.indexOf(rawPart) >= 0 ? rawPart : rawPart);
      if (!isKnownPart) {
        part = ensureImportedPart(part, rawPart);
        partIds.push(part);
        rebuildPartSelect();
        renderPalette();
        renderAutoPartOrder();
      } else if (!members[part]) {
        members[part] = [];
      }
      if (importedMemberPartOrder.indexOf(part) < 0) importedMemberPartOrder.push(part);

      for (var i = 1; i < rows.length; i++) {
        var row = rows[i];
        if (!row || !row[0]) continue;
        addMember(part, row[0], row[2], row[3], getNicknameFromRow(rows, row));
        importedAny = true;
      }
    }

    // Fallback: 1枚のシートに「名前・パート・身長・最前列」が並ぶ形式。
    if (!importedAny && wb.SheetNames.length > 0) {
      var sheet = wb.Sheets[wb.SheetNames[0]];
      var rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });
      for (var i = 1; i < rows.length; i++) {
        var row = rows[i];
        if (!row || !row[0]) continue;
        var p = String(row[1] || '').trim();
        if (!p) continue;
        var basePart = p.toUpperCase();
        if (['S','A','T','B'].indexOf(basePart) < 0 && !parts.some(function (x) { return x.id === p; })) {
          ensureImportedPart(p, p);
        }
        var actualPart = parts.some(function (x) { return x.id === basePart; }) ? basePart : p;
        if (!members[actualPart]) members[actualPart] = [];
        if (importedMemberPartOrder.indexOf(actualPart) < 0) importedMemberPartOrder.push(actualPart);
        addMember(actualPart, row[0], row[2], row[3], getNicknameFromRow(rows, row));
        importedAny = true;
      }
      rebuildPartSelect();
      renderPalette();
    }
  }

  function parseCsv(wb) {
    var sheet = wb.Sheets[wb.SheetNames[0]];
    var rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });
    for (var i = 1; i < rows.length; i++) {
      var row = rows[i];
      if (!row || !row[0]) continue;
      var p = String(row[1] || '').trim();
      if (!p) continue;
      var basePart = p.toUpperCase();
      if (['S','A','T','B'].indexOf(basePart) < 0 && !parts.some(function (x) { return x.id === p; })) {
        ensureImportedPart(p, p);
      }
      var actualPart = parts.some(function (x) { return x.id === basePart; }) ? basePart : p;
      if (!members[actualPart]) members[actualPart] = [];
      if (importedMemberPartOrder.indexOf(actualPart) < 0) importedMemberPartOrder.push(actualPart);
      addMember(actualPart, row[0], row[2], row[3], getNicknameFromRow(rows, row));
    }
    rebuildPartSelect();
    renderPalette();
  }

  function getNicknameFromRow(rows, row) {
    if (!rows || !rows.length || !row) return '';
    var header = (rows[0] || []).map(function(v){ return String(v == null ? '' : v).trim().toLowerCase(); });
    var idx = -1;
    for (var i=0;i<header.length;i++) {
      if (header[i] === 'ニックネーム' || header[i] === 'nickname' || header[i] === 'nick name' || header[i] === '呼び名') { idx=i; break; }
    }
    return idx >= 0 ? String(row[idx] == null ? '' : row[idx]).trim() : '';
  }

  function addMember(part, rawName, rawHeight, rawFront, rawNickname) {
    var name = String(rawName).trim();
    if (!name) return;
    var surname = name.indexOf(' ') >= 0 ? name.split(' ')[0] :
                  name.indexOf('　') >= 0 ? name.split('　')[0] : name;
    var given = '';
    if (name.indexOf(' ') >= 0) given = name.split(' ').slice(1).join(' ');
    else if (name.indexOf('　') >= 0) given = name.split('　').slice(1).join('　');
    var h = null;
    if (rawHeight != null) {
      h = parseFloat(rawHeight);
      if (isNaN(h)) h = null;
    }
    var front = rawFront != null && (rawFront === 1 || rawFront === '1' || rawFront === true);
    var nickname = String(rawNickname == null ? '' : rawNickname).trim();
    members[part].push({ name: name, nickname: nickname, memberId: '', surname: surname, given: given, display: surname, height: h, part: part, front: front });
  }

  function finalizeMemberIdentities() {
    var all = Object.values(members).flat();
    var seen = {};
    all.forEach(function(m){
      m.nickname = String(m.nickname || '').trim();
      var base = String(m.part || '') + '|' + normalizeCheckName(m.name) + '|' + normalizeCheckName(m.nickname);
      seen[base] = (seen[base] || 0) + 1;
      // 内部IDは画面やExcelには表示しない。名簿を同じ順序で読み込めば同じIDになる。
      m.memberId = 'MID|' + encodeURIComponent(String(m.part || '')) + '|' + encodeURIComponent(normalizeCheckName(m.name)) + '|' + encodeURIComponent(normalizeCheckName(m.nickname)) + '|' + seen[base];
    });
  }

  function ensureMemberIdentities(memberMap) {
    var map = memberMap || members;
    var all=[]; Object.keys(map||{}).forEach(function(pid){ (map[pid]||[]).forEach(function(m){ if(!m.part)m.part=pid; all.push(m); }); });
    var seen={};
    all.forEach(function(m){
      m.nickname=String(m.nickname||'').trim();
      if(!m.surname){ var n=String(m.name||''); m.surname=n.indexOf(' ')>=0?n.split(' ')[0]:(n.indexOf('　')>=0?n.split('　')[0]:n); }
      if(m.given==null) m.given='';
      var base=String(m.part||'')+'|'+normalizeCheckName(m.name)+'|'+normalizeCheckName(m.nickname);
      seen[base]=(seen[base]||0)+1;
      if(!m.memberId) m.memberId='MID|'+encodeURIComponent(String(m.part||''))+'|'+encodeURIComponent(normalizeCheckName(m.name))+'|'+encodeURIComponent(normalizeCheckName(m.nickname))+'|'+seen[base];
    });
  }

  function computeDisplayNames() {
    ensureMemberIdentities(members);
    var all = Object.values(members).flat();
    var surnameCounts = {};
    var exactByPart = {};
    for (var i = 0; i < all.length; i++) {
      surnameCounts[all[i].surname] = (surnameCounts[all[i].surname] || 0) + 1;
      var ek=String(all[i].part||'')+'|'+normalizeCheckName(all[i].name);
      exactByPart[ek]=(exactByPart[ek]||0)+1;
    }
    var ambiguous=[];
    for (var j = 0; j < all.length; j++) {
      var m=all[j], key=String(m.part||'')+'|'+normalizeCheckName(m.name);
      if (exactByPart[key] > 1) {
        m.display = m.nickname || m.name;
        if(!m.nickname) ambiguous.push(m.part+' '+m.name);
      } else if (surnameCounts[m.surname] > 1 && m.given) {
        m.display = m.surname + m.given.charAt(0);
      } else {
        m.display = m.surname;
      }
    }
    // 同パート同姓同名ではニックネーム自体も一意である必要がある。
    var nickSeen={}, nickBad=[];
    all.forEach(function(m){ var ek=String(m.part||'')+'|'+normalizeCheckName(m.name); if(exactByPart[ek]>1 && m.nickname){ var nk=ek+'|'+normalizeCheckName(m.nickname); nickSeen[nk]=(nickSeen[nk]||0)+1; if(nickSeen[nk]===2) nickBad.push(m.part+' '+m.name+'（'+m.nickname+'）'); } });
    if(ambiguous.length || nickBad.length){
      var msg='同じパートに同姓同名のメンバーがいます。\n';
      if(ambiguous.length) msg+='ニックネーム未設定：'+Array.from(new Set(ambiguous)).join('、')+'\n';
      if(nickBad.length) msg+='ニックネーム重複：'+Array.from(new Set(nickBad)).join('、')+'\n';
      msg+='該当者はメンバー表の「ニックネーム」列に、それぞれ異なる呼び名を設定してください。';
      setTimeout(function(){ alert(msg); },0);
    }
  }

  /* ═══════════ Placement Check ═══════════ */
  function normalizeCheckName(name) {
    return String(name == null ? '' : name).replace(/[\u3000\s]+/g, '').trim();
  }

  function checkMemberKey(partId, fullName) {
    return String(partId || '') + '|' + normalizeCheckName(fullName);
  }

  function findMemberForPlacedCell(cell, sourceMembers) {
    if (!cell || !cell.name || !cell.part) return null;
    var list = (sourceMembers[cell.part] || []);
    var nameKey = normalizeCheckName(cell.name);
    // Newer placements keep the exact roster identity.
    if (cell.memberKey) {
      for (var i = 0; i < list.length; i++) {
        if (memberKeyForMember(list[i]) === cell.memberKey || checkMemberKey(cell.part, list[i].name) === cell.memberKey) return list[i];
      }
    }
    // Exact full-name entry is safest when users typed the full name.
    for (var j = 0; j < list.length; j++) {
      if (normalizeCheckName(list[j].name) === nameKey) return list[j];
    }
    // Existing sheets store display names (usually surname, or surname+given initial).
    var matches = list.filter(function (m) { return normalizeCheckName(m.display || m.name) === nameKey; });
    return matches.length === 1 ? matches[0] : null;
  }

  function getPlacementCheck(gridArg, membersArg) {
    var sourceGrid = Array.isArray(gridArg) ? gridArg : grid;
    var sourceMembers = membersArg || members;
    var roster = {};
    var rosterDuplicateKeys = {};
    var rosterTotal = 0;
    var fullNameCounts = {};
    Object.keys(sourceMembers || {}).forEach(function (partId) {
      (sourceMembers[partId] || []).forEach(function (m) {
        var fullName = String(m.name || '').trim();
        if (!fullName) return;
        var nk = normalizeCheckName(fullName);
        fullNameCounts[nk] = (fullNameCounts[nk] || 0) + 1;
      });
    });
    function placementCheckLabel(fullName, nickname, partId) {
      var name = String(fullName || '').trim();
      if ((fullNameCounts[normalizeCheckName(name)] || 0) <= 1) return name;
      var nick = String(nickname || '').trim();
      return nick ? name + '（' + nick + '）' : name + '［' + String(partId || '') + '］';
    }
    Object.keys(sourceMembers || {}).forEach(function (partId) {
      (sourceMembers[partId] || []).forEach(function (m) {
        var fullName = String(m.name || '').trim();
        if (!fullName) return;
        var key = memberKeyForMember(m);
        if (!roster[key]) roster[key] = { name: fullName, nickname: m.nickname || '', checkLabel: placementCheckLabel(fullName, m.nickname, partId), display: m.display || fullName, part: partId, count: 0 };
        roster[key].count++;
        rosterTotal++;
        if (roster[key].count > 1) rosterDuplicateKeys[key] = roster[key];
      });
    });

    var placed = {};
    var namedCellCount = 0;
    var emptyNameCells = [];
    var unknownNames = {};
    for (var r = 0; r < sourceGrid.length; r++) {
      for (var c = 0; c < sourceGrid[r].length; c++) {
        var cell = sourceGrid[r][c] || {};
        var name = String(cell.name || '').trim();
        if (cell.part && !name) emptyNameCells.push({ row: r, col: c, part: cell.part });
        if (!name) continue;
        namedCellCount++;
        var member = findMemberForPlacedCell(cell, sourceMembers);
        if (!member) {
          var unknownKey = checkMemberKey(cell.part, name);
          if (!unknownNames[unknownKey]) unknownNames[unknownKey] = { name: name, part: cell.part, count: 0, cells: [] };
          unknownNames[unknownKey].count++;
          unknownNames[unknownKey].cells.push({ row: r, col: c, part: cell.part });
          continue;
        }
        var key = memberKeyForMember(member);
        if (!placed[key]) placed[key] = { name: member.name, nickname: member.nickname || '', checkLabel: placementCheckLabel(member.name, member.nickname, member.part), display: member.display || member.name, part: member.part, count: 0, cells: [] };
        placed[key].count++;
        placed[key].cells.push({ row: r, col: c, part: cell.part });
      }
    }

    var missing = [];
    var duplicates = [];
    Object.keys(roster).forEach(function (key) {
      var expected = roster[key].count;
      var actual = placed[key] ? placed[key].count : 0;
      if (actual < expected) missing.push({ name: roster[key].name, checkLabel: roster[key].checkLabel, display: roster[key].display, part: roster[key].part, count: expected - actual });
      if (actual > expected) duplicates.push({ name: roster[key].name, checkLabel: roster[key].checkLabel, display: roster[key].display, part: roster[key].part, count: actual - expected, cells: placed[key].cells });
    });

    return {
      rosterTotal: rosterTotal,
      namedCellCount: namedCellCount,
      missing: missing,
      duplicates: duplicates,
      rosterDuplicates: Object.keys(rosterDuplicateKeys).map(function(k){ return rosterDuplicateKeys[k]; }),
      emptyNameCells: emptyNameCells,
      unknownNames: Object.keys(unknownNames).map(function (k) { return unknownNames[k]; })
    };
  }

  function placementCheckHasIssues(result) {
    return !!(result && (result.missing.length || result.duplicates.length || result.rosterDuplicates.length || result.emptyNameCells.length || result.unknownNames.length));
  }

  function formatPlacementCheck(result, compact) {
    if (!result || result.rosterTotal === 0) return { summary: 'メンバー未読み込み', html: '<span class="check-muted">メンバーを読み込むと配置をチェックできます。</span>' };
    var issues = placementCheckHasIssues(result);
    var missingCount = result.missing.reduce(function(a,x){return a+x.count;},0);
    var duplicateCount = result.duplicates.reduce(function(a,x){return a+x.count;},0);
    var summary = '配置人数 ' + result.namedCellCount + ' / メンバー ' + result.rosterTotal + '　未配置 ' + missingCount + '　重複 ' + duplicateCount;
    if (!issues) {
      return { summary: summary, html: '<div class="check-ok check-final-ok">✓ 配置OK　全員が1回ずつ配置されています</div>' };
    }
    var html = '';
    if (result.rosterDuplicates.length) {
      html += '<div class="check-section"><div class="check-warn">⚠ 名簿の重複：' + result.rosterDuplicates.length + '件</div><ul>';
      result.rosterDuplicates.forEach(function (x) { html += '<li>' + escHtml(x.part) + '　' + escHtml(x.checkLabel || x.name) + ' → 名簿に' + x.count + '件登録</li>'; });
      html += '</ul></div>';
    }
    if (result.missing.length) {
      html += '<div class="check-section"><div class="check-warn">⚠ 未配置：' + result.missing.reduce(function(a,x){return a+x.count;},0) + '名</div><ul>';
      result.missing.forEach(function (x) { html += '<li>' + escHtml(x.part) + '　' + escHtml(x.checkLabel || x.name) + (x.count > 1 ? ' ×' + x.count : '') + '</li>'; });
      html += '</ul></div>';
    }
    if (result.duplicates.length) {
      html += '<div class="check-section"><div class="check-warn">⚠ 重複：' + result.duplicates.reduce(function(a,x){return a+x.count;},0) + '件</div><ul>';
      result.duplicates.forEach(function (x) {
        var loc = x.cells.map(function(c){ return ((c.row === 0 && $('flatFirst').checked) ? 'ベタ' : (c.row + ($('flatFirst').checked ? 0 : 1)) + '段目') + ' ' + (c.col + 1) + '番'; }).join(' / ');
        html += '<li>' + escHtml(x.part) + '　' + escHtml(x.checkLabel || x.name) + ' → ' + x.count + '件超過' + (loc ? '<br><span class="check-muted">　' + escHtml(loc) + '</span>' : '') + '</li>';
      });
      html += '</ul></div>';
    }
    if (result.emptyNameCells.length) {
      html += '<div class="check-section"><div class="check-warn">⚠ 名前なしセル：' + result.emptyNameCells.length + 'セル</div></div>';
    }
    if (result.unknownNames.length) {
      html += '<div class="check-section"><div class="check-warn">⚠ 名簿にない名前：' + result.unknownNames.length + '件</div><ul>';
      result.unknownNames.forEach(function (x) { html += '<li>' + escHtml(x.name) + '</li>'; });
      html += '</ul></div>';
    }
    return { summary: summary, html: html };
  }

  function updatePlacementCheck() {
    var summaryEl = $('placementCheckSummary');
    var detailsEl = $('placementCheckDetails');
    if (!summaryEl || !detailsEl) return;
    var result = getPlacementCheck(grid, members);
    var view = formatPlacementCheck(result);
    summaryEl.textContent = view.summary;
    detailsEl.innerHTML = view.html;
  }

  function currentPatternComparable() {
    return {
      grid: grid,
      parts: parts,
      autoPartOrder: autoPartOrder,
      members: members,
      songVoiceData: songVoiceData,
      seatAlignment: seatAlignment()
    };
  }

  function updateSaveStateBadge() {
    var el = $('saveStateBadge');
    if (!el) return;
    if (currentPattern < 0 || !patterns[currentPattern]) {
      el.textContent = '未保存（未追加）';
      el.className = 'save-state-badge is-new';
      return;
    }
    var p = patterns[currentPattern];
    var saved = { grid:p.grid||[], parts:p.parts||[], autoPartOrder:p.autoPartOrder||[], members:p.members||{}, songVoiceData:p.songVoiceData||{songs:[],activeSongId:null,showOnStage:false}, seatAlignment:p.seatAlignment||'left' };
    var changed = patternNameDirty || JSON.stringify(currentPatternComparable()) !== JSON.stringify(saved);
    el.textContent = changed ? '● 未保存の変更あり' : '保存済み';
    el.className = 'save-state-badge ' + (changed ? 'is-dirty' : 'is-saved');
  }

  function updateMemberCounts() {
    var container = document.querySelector('.counts');
    if (!container) return;
    container.innerHTML = '';
    parts.forEach(function (p) {
      var memberCount = (members[p.id] || []).length;
      var paintedCount = 0;
      grid.forEach(function (row) {
        row.forEach(function (cell) {
          if (cell.part === p.id) paintedCount++;
        });
      });
      var ratio = memberCount > 0 ? Math.round((paintedCount / memberCount) * 100) : 0;
      var span = document.createElement('span');
      span.title = p.name + '：色付け済みセル / メンバー数';
      span.innerHTML = '<b>' + escHtml(p.id) + '</b> <strong>' + paintedCount + '/' + memberCount + '</strong><small>' + ratio + '%</small>';
      container.appendChild(span);
    });
    var selectionEl = $('selectionCount');
    if (selectionEl) selectionEl.innerHTML = '選択セル: <b>' + selectedCells.length + '</b>';
    var clearSelectionBtn = $('clearSelectedCells');
    var deselectBtn = $('deselectAllCells');
    var hasSelection = selectedCells.length > 0;
    if (clearSelectionBtn) clearSelectionBtn.disabled = !hasSelection;
    if (deselectBtn) deselectBtn.disabled = !hasSelection;
    // パートが別の方法で復活した場合（メンバー表/配置パターン/JSONの読み込み等）は、
    // そのパートについて「削除したパートを復元」を表示する必要がない。
    pruneDeletedPartHistory();
    var restoreBtn = $('restorePart');
    var hasRestorablePart = deletedPartHistory.length > 0;
    if (restoreBtn) {
      restoreBtn.disabled = !hasRestorablePart;
      restoreBtn.style.display = hasRestorablePart ? '' : 'none';
    }
    renderDeletedPartsList();
    updatePlacementCheck();
    updateSaveStateBadge();
  }

  // v68: seat alignment is independent of the existing Excel center highlight.
  function seatAlignment() { return $('seatAlignment') ? $('seatAlignment').value : 'left'; }
  function excelSeatStart(maxCols, cols) { var mode = seatAlignment(); return mode === 'center' ? 2 + (maxCols - cols) : mode === 'right' ? 2 + 2 * (maxCols - cols) : 2; }

  /* ═══════════ 02 Layout ═══════════ */
  function renderColumnInputs() {
    var n = parseInt($('columnCount').value) || 6;
    var isFlat = $('flatFirst').checked;
    var container = $('columnInputs');
    // Preserve existing values if count unchanged
    var oldVals = [];
    container.querySelectorAll('.col-count').forEach(function (inp) {
      oldVals.push(inp.value);
    });
    container.innerHTML = '';
    for (var i = 0; i < n; i++) {
      var labelText = (i === 0 && isFlat) ? 'ベタ' : ((i + (isFlat ? 0 : 1)) + '段目');
      var el = document.createElement('label');
      var val = (i < oldVals.length) ? oldVals[i] : '10';
      el.innerHTML = labelText + '<input type="number" min="1" max="40" value="' + val + '" class="col-count" data-idx="' + i + '">';
      container.appendChild(el);
    }
  }

  // 総人数を現在の縦列数で割り、各列に必要な収容人数を切り上げで設定する。
  // 例：41人÷4列 → 11人、64人÷5列 → 13人。
  // 「全員が入ること」を優先するため、各列を同じ人数にする。
  function autoBalanceColumnCounts() {
    var total = Object.values(members).flat().length;
    var inputs = $('columnInputs').querySelectorAll('.col-count');
    if (!inputs.length || total <= 0) return;
    var columns = inputs.length;
    var perColumn = Math.ceil(total / columns);
    inputs.forEach(function (inp) { inp.value = perColumn; });
  }

  function copyFirst() {
    pushUndo('人数設定を変更');
    var inputs = $('columnInputs').querySelectorAll('.col-count');
    if (inputs.length === 0) return;
    var val = inputs[0].value;
    for (var i = 1; i < inputs.length; i++) inputs[i].value = val;
  }

  function buildStageGrid() {
    var inputs = $('columnInputs').querySelectorAll('.col-count');
    if (inputs.length === 0) return;
    pushUndo('レイアウトを作成');
    grid = [];
    for (var i = 0; i < inputs.length; i++) {
      var count = parseInt(inputs[i].value) || 8;
      var row = [];
      for (var j = 0; j < count; j++) row.push({ part: '', name: '' });
      grid.push(row);
    }
    selectedCells = [];
    // 「レイアウトを作成」は座席だけを作り、パートも名前も入れない。
    // パートの位置は利用者が決める。
    renderStage();
    updateMemberCounts();
    toast('レイアウトを作成しました');
  }

  /* ═══════════ Stage Rendering ═══════════ */
  function renderStage() {
    var canvas = $('stageCanvas');
    resetSwapGesture();
    var swapping = cellMode !== 'select' && !exportMode;
    canvas.classList.toggle('swap-mode', swapping);
    updateCellModeUI();
    if (grid.length === 0) {
      canvas.innerHTML = '<div class="empty-state">レイアウトを作成すると、ここにステージシートが表示されます。</div>';
      return;
    }

    var isFlat = $('flatFirst').checked;
    var maxCols = 0;
    for (var r = 0; r < grid.length; r++) if (grid[r].length > maxCols) maxCols = grid[r].length;
    var numRows = grid.length;

    // Calculate cell width to fit in viewport without scrolling
    var viewW = document.documentElement.clientWidth;
    var availW = viewW - 340 - 120; // sidebar(340) + paddings/borders/row-label(120)
    var cellGap = 7;
    var cellW = Math.min(80, Math.floor((availW - (maxCols - 1) * cellGap) / maxCols));
    if (cellW < 40) cellW = 40;

    var html = '<div class="stage-grid-wrap">';
    html += '<div class="stage-grid" style="display:flex;flex-direction:column;align-items:stretch;gap:7px;">';

    // Rows from back (top) to front (bottom)
    for (var ri = numRows - 1; ri >= 0; ri--) {
      var row = grid[ri];
      var cols = row.length;
      var labelText = (ri === 0 && isFlat) ? 'ベタ' : ((ri + (isFlat ? 0 : 1)) + '段目');

      var seatIndent = seatAlignment() === 'center' ? (maxCols - cols) * (cellW + cellGap) / 2 : seatAlignment() === 'right' ? (maxCols - cols) * (cellW + cellGap) : 0;
      html += '<div style="display:flex;align-items:stretch;justify-content:flex-start;gap:7px;">';
      html += '<div class="row-label">' + labelText + '</div>';
      if (seatIndent) html += '<div style="width:' + seatIndent + 'px;flex:0 0 ' + seatIndent + 'px"></div>';
      for (var ci = 0; ci < cols; ci++) {
        var cell = row[ci];
        var isSelected = selectedCells.some(function (s) { return s.row === ri && s.col === ci; });
        var partInfo = getPartInfo(cell.part);
        var bg = '';
        var bgPattern = '';
        var voiceVisual = getVoiceVisualForCell(cell);
        if (voiceVisual) {
          bg = 'background-color:' + voiceVisual.color + ';';
          bgPattern = getPatternCSS(voiceVisual.color, voiceVisual.pattern);
        } else if (partInfo) {
          bg = 'background-color:' + partInfo.color + ';';
          bgPattern = getPatternCSS(partInfo.color, partInfo.pattern || 'solid');
        }
        if (exportMode && $('centerMark').checked) {
          var mark = centerMarkForSeat(maxCols, cols, ci, seatAlignment());
          if (mark === 'person') bg += 'border:3px solid #e00000;';
          else if (mark) bg += 'border-' + mark + ':3px solid #e00000;';
        }
        var selClass = isSelected ? ' selected' : '';

        var swapAttributes = swapping ? ' role="button" tabindex="0" aria-label="' + escHtml(labelText + ' ' + (ci + 1) + '席 ' + (cell.part || 'パート未設定') + ' ' + (cell.name || '空席')) + '"' : '';
        html += '<div class="stage-cell' + selClass + '" data-row="' + ri + '" data-col="' + ci + '"' + swapAttributes + ' style="width:' + cellW + 'px;flex:0 0 ' + cellW + 'px;' + bg + bgPattern + '">';
        var voiceBadge = getVoiceBadgeForCell(cell);
        if (false && voiceBadge) html += '<span class="voice-badge">' + escHtml(voiceBadge) + '</span>';
        if (exportMode) {
          // Export: plain text only, like Excel
          html += '<span class="name">' + escHtml(cell.name || cell.part || '') + '</span>';
        } else if (swapping) {
          // 入れ替え中は名前欄を読み取り表示にし、入力・選択との競合を防ぐ。
          html += '<span class="swap-cell-part">' + escHtml(cell.part || '—') + '</span>';
          html += '<span class="swap-cell-name">' + escHtml(cell.name || '空席') + '</span>';
        } else if (cell.part) {
          var partMembers = getMembersForPart(cell.part);
          html += '<select class="member-select" data-row="' + ri + '" data-col="' + ci + '">';
          html += '<option value="">' + escHtml(cell.part) + '</option>';
          var hasSelectedMemberOption = false;
          for (var m = 0; m < partMembers.length; m++) {
            var mem = partMembers[m];
            // V60: JSON復元後は、保存時のセル表示名を最優先する。
            // memberKey が一致していても、現在の名簿側displayが保存時と異なる場合は
            // 下で「保存済み表示名」を選択肢として追加し、S/A/T/Bへフォールバックさせない。
            var sameSavedDisplay = cell.name === mem.display;
            var sameIdentity = !!cell.memberKey && memberKeyForMember(mem) === cell.memberKey;
            var useThisOption = sameSavedDisplay && (!cell.memberKey || sameIdentity);
            if (useThisOption) hasSelectedMemberOption = true;
            var sel = useThisOption ? ' selected' : '';
            html += '<option value="' + escHtml(mem.display) + '"' + sel + '>' + escHtml(mem.display) + '</option>';
          }
          // 保存済みの表示名（例：山田花）が現在の候補に無くても消さない。
          // これによりJSON読込後、セレクトが先頭のパート記号「S」へ戻るのを防ぐ。
          if (cell.name && !hasSelectedMemberOption) {
            html += '<option value="' + escHtml(cell.name) + '" selected>' + escHtml(cell.name) + '</option>';
          }
          html += '</select>';
          // Free-text input always available, always shows current name
          html += '<input class="member-free-input" data-row="' + ri + '" data-col="' + ci + '" placeholder="任意入力" value="' + escHtml(cell.name || '') + '">';
        } else {
          var displayName = cell.name || '';
          html += '<span class="name">' + escHtml(displayName) + '</span>';
        }
        html += '</div>';
      }
      html += '</div>';
    }
    html += '</div>'; // stage-grid

    // Audience line
    html += '<div class="front-label">↓ 客 席 ↓</div>';

    html += '</div>'; // stage-grid-wrap
    canvas.innerHTML = html;

    // 従来の複数セル選択・名前入力は通常モードのみ。
    // 入れ替えは canvas の Pointer Events で扱う。
    if (swapping) return;
    // Bind events
    canvas.querySelectorAll('.stage-cell').forEach(function (cell) {
      cell.addEventListener('mousedown', onCellMouseDown);
      cell.addEventListener('mouseenter', onCellMouseEnter);
      cell.addEventListener('click', onCellClick);
    });
    document.addEventListener('mouseup', onMouseUp);
    canvas.querySelectorAll('.member-select').forEach(function (sel) {
      sel.addEventListener('mousedown', selectCellFromControl);
      sel.addEventListener('change', onMemberSelect);
      sel.addEventListener('click', function (e) { e.stopPropagation(); });
    });
    canvas.querySelectorAll('.member-free-input').forEach(function (inp) {
      inp.addEventListener('mousedown', selectCellFromControl);
      inp.addEventListener('change', onFreeInput);
      inp.addEventListener('click', function (e) { e.stopPropagation(); });
    });
  }

  function safeStageColor(c) { return /^#[0-9a-f]{6}$/i.test(String(c)) ? c : "#cccccc"; }
  function escHtml(s) {
    if (!s) return '';
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  function getPartInfo(partId) {
    if (!partId) return null;
    var p = parts.find(function (x) { return x.id === partId; });
    if (p) return { color: safeStageColor(p.color), label: p.name, pattern: p.pattern };
    return null;
  }

  function getMembersForPart(part) {
    return members[part] || [];
  }

  function getAllMembersGrouped() {
    return parts.map(function (p) {
      return { id: p.id, name: p.name, members: members[p.id] || [] };
    });
  }

  function getPatternCSS(color, pattern) {
    if (!pattern || pattern === 'solid') return '';
    // SVG data URI patterns for html2canvas compatibility
    var svg;
    switch (pattern) {
      case 'vertical':
        svg = '<svg xmlns="http://www.w3.org/2000/svg" width="8" height="8"><rect width="8" height="8" fill="' + color + '"/><rect x="3" width="2" height="8" fill="white" opacity="0.6"/></svg>';
        break;
      case 'check':
        svg = '<svg xmlns="http://www.w3.org/2000/svg" width="8" height="8"><rect width="8" height="8" fill="' + color + '"/><rect x="0" y="0" width="1" height="8" fill="white" opacity="0.5"/><rect x="0" y="0" width="8" height="1" fill="white" opacity="0.5"/></svg>';
        break;
      case 'diagonal':
        svg = '<svg xmlns="http://www.w3.org/2000/svg" width="8" height="8"><rect width="8" height="8" fill="' + color + '"/><path d="M-1,1 l2,-2 M0,8 l8,-8 M7,9 l2,-2" stroke="white" stroke-width="1.5" opacity="0.6"/></svg>';
        break;
      default: return '';
    }
    return 'background-image:url(data:image/svg+xml,' + encodeURIComponent(svg) + ');background-size:8px 8px;';
  }

  function darkenColor(hex, amount) {
    var r = Math.max(0, Math.round(parseInt(hex.slice(1, 3), 16) * (1 - amount)));
    var g = Math.max(0, Math.round(parseInt(hex.slice(3, 5), 16) * (1 - amount)));
    var b = Math.max(0, Math.round(parseInt(hex.slice(5, 7), 16) * (1 - amount)));
    return 'rgb(' + r + ',' + g + ',' + b + ')';
  }

  function darkenColorHex(hex, amount) {
    var r = Math.max(0, Math.round(parseInt(hex.slice(1, 3), 16) * (1 - amount)));
    var g = Math.max(0, Math.round(parseInt(hex.slice(3, 5), 16) * (1 - amount)));
    var b = Math.max(0, Math.round(parseInt(hex.slice(5, 7), 16) * (1 - amount)));
    return ((1 << 24) + (r << 16) + (g << 8) + b).toString(16).slice(1).toUpperCase();
  }

  function appPatternToExcel(pattern) {
    switch (pattern) {
      case 'vertical': return 'darkVertical';
      case 'check': return 'lightGrid';
      case 'diagonal': return 'darkDown';
      default: return 'solid';
    }
  }

  /* ═══════════ Undo ═══════════ */
  function cloneStateForUndo() {
    return {
      grid: JSON.parse(JSON.stringify(grid)),
      parts: JSON.parse(JSON.stringify(parts)),
      autoPartOrder: JSON.parse(JSON.stringify(autoPartOrder)),
      members: JSON.parse(JSON.stringify(members)),
      selectedCells: JSON.parse(JSON.stringify(selectedCells)),
      activeSwatch: activeSwatch,
      editingPartId: editingPartId,
      patternName: $('patternName').value,
      columnCount: $('columnCount').value,
      columnCounts: Array.from(document.querySelectorAll('.col-count'), function (inp) { return inp.value; }),
      flatFirst: $('flatFirst').checked,
      piano: $('piano').value,
      conductor: $('conductor').checked,
      centerMark: $('centerMark').checked,
      seatAlignment: seatAlignment(),
      songVoiceData: JSON.parse(JSON.stringify(songVoiceData))
    };
  }

  function statesEqual(a, b) {
    return JSON.stringify(a) === JSON.stringify(b);
  }

  function pushUndo(label, completedAction) {
    if (isRestoringUndo) return;
    var snap = cloneStateForUndo();
    // パート割当の取消しは最後の確定操作の状態に戻す。
    // 直前に選択したセルや、選択待ちの色を残して誤操作を起こさない。
    if (completedAction) {
      snap.selectedCells = [];
      snap.activeSwatch = '';
    }
    var last = undoHistory.length ? undoHistory[undoHistory.length - 1].state : null;
    if (!completedAction && last && statesEqual(last, snap)) return;
    undoHistory.push({ label: label || '', state: snap });
    if (undoHistory.length > MAX_UNDO) undoHistory.shift();
    updateUndoButton();
  }

  function updateUndoButton() {
    var btn = $('undoButton');
    if (!btn) return;
    btn.disabled = undoHistory.length === 0;
    btn.title = undoHistory.length ? ('「' + (undoHistory[undoHistory.length - 1].label || '直前の状態') + '」を取り消す') : '戻せる操作はありません';
  }

  function undoLast() {
    if (!undoHistory.length) return;
    var item = undoHistory.pop();
    var st = item.state;
    isRestoringUndo = true;
    try {
      grid = JSON.parse(JSON.stringify(st.grid));
      parts = JSON.parse(JSON.stringify(st.parts));
      autoPartOrder = Array.isArray(st.autoPartOrder) ? JSON.parse(JSON.stringify(st.autoPartOrder)) : parts.map(function (x) { return x.id; });
      normalizeAutoPartOrder();
      members = JSON.parse(JSON.stringify(st.members));
      selectedCells = JSON.parse(JSON.stringify(st.selectedCells));
      activeSwatch = st.activeSwatch || '';
      editingPartId = st.editingPartId || null;
      $('patternName').value = st.patternName || '配置パターン 1';
      $('columnCount').value = st.columnCount || '5';
      $('flatFirst').checked = !!st.flatFirst;
      $('piano').value = st.piano || 'center';
      $('conductor').checked = st.conductor !== false;
      $('centerMark').checked = !!st.centerMark;
      $('seatAlignment').value = st.seatAlignment || 'left';
      songVoiceData = normalizeSongVoiceData(st.songVoiceData);
      rebuildPartSelect();
      renderColumnInputs();
      if (Array.isArray(st.columnCounts)) {
        document.querySelectorAll('.col-count').forEach(function (inp, i) {
          if (st.columnCounts[i] != null) inp.value = st.columnCounts[i];
        });
      }
      syncPartPatternUI();
      renderPalette();
      renderAutoPartOrder();
      updateMemberCounts();
      // 保存されているメンバー表示名・IDをそのまま維持する。
      prepareImportedMemberDisplays(members);
      renderPatternTabs();
      renderStage();
    } finally {
      isRestoringUndo = false;
    }
    updateUndoButton();
    toast('一つ前の状態に戻しました');
  }

  /* ═══════════ v1.4 Cell Swap ═══════════ */
  function canSwap() {
    return cellMode !== 'select' && !exportMode && (!window.StageCloud || window.StageCloud.canEdit());
  }

  function swapCellRef(node) {
    var el = node && node.closest ? node.closest('.stage-cell') : null;
    if (!el || !$('stageCanvas').contains(el)) return null;
    var row = Number(el.dataset.row), col = Number(el.dataset.col);
    return Number.isInteger(row) && Number.isInteger(col) && grid[row] && grid[row][col] ? { row: row, col: col } : null;
  }

  function sameCell(a, b) {
    return !!a && !!b && a.row === b.row && a.col === b.col;
  }

  function swapCellValue(ref) {
    return ref && grid[ref.row] && grid[ref.row][ref.col];
  }

  function cellRefElement(ref) {
    return ref && $('stageCanvas').querySelector('.stage-cell[data-row="' + ref.row + '"][data-col="' + ref.col + '"]');
  }

  function swapRefAt(x, y) {
    return swapCellRef(document.elementFromPoint(x, y));
  }

  function cellDescription(ref) {
    var c = swapCellValue(ref);
    if (!c) return '';
    return (c.part || '未設定') + ' ' + (c.name || '空席');
  }

  function modeInstruction() {
    if (cellMode === 'whole') return 'ドラッグ先のセルと、パート・色・名前をまとめて交換します。2回クリック／タップでも交換できます。';
    if (cellMode === 'names') return '同じパートのセル同士で名前を交換します。ドラッグ、または2回クリック／タップ。';
    return 'セルをクリック、またはドラッグで複数選択してパートを割り当てます。';
  }

  function setSwapHint(text) {
    if ($('cellModeHint')) $('cellModeHint').textContent = text || modeInstruction();
  }

  function updateCellModeUI() {
    var bar = $('cellOperationBar');
    if (!bar) return;
    bar.querySelectorAll('[data-cell-mode]').forEach(function (btn) {
      btn.setAttribute('aria-pressed', String(btn.dataset.cellMode === cellMode));
    });
    setSwapHint(swapPending ? '交換元：' + cellDescription(swapPending) + '。交換先のセルを選択してください。' : '');
  }

  function markSwapCells(from, to) {
    var canvas = $('stageCanvas');
    if (!canvas) return;
    canvas.querySelectorAll('.swap-source,.swap-target,.swap-invalid').forEach(function (el) {
      el.classList.remove('swap-source', 'swap-target', 'swap-invalid');
    });
    if (from && cellRefElement(from)) cellRefElement(from).classList.add('swap-source');
    if (to && !sameCell(from, to) && cellRefElement(to)) {
      cellRefElement(to).classList.add(swapProblem(from, to) ? 'swap-invalid' : 'swap-target');
    }
  }

  function endSwapDrag() {
    var drag = swapDrag;
    swapDrag = null;
    var canvas = $('stageCanvas');
    if (drag && canvas && canvas.hasPointerCapture && canvas.hasPointerCapture(drag.id)) {
      try { canvas.releasePointerCapture(drag.id); } catch (_) {}
    }
  }

  function resetSwapGesture() {
    endSwapDrag();
    swapPending = null;
    markSwapCells(null, null);
    setSwapHint('');
  }

  function setCellMode(mode) {
    if (window.StageCloud && !window.StageCloud.canEdit()) return;
    if (['select', 'whole', 'names'].indexOf(mode) < 0 || mode === cellMode) return;
    resetSwapGesture();
    selectedCells = [];
    activeSwatch = '';
    isDragging = false;
    didDragSelection = false;
    mouseDownCellWasSelected = false;
    cellMode = mode;
    renderPalette();
    updateMemberCounts();
    renderStage();
  }

  function swapProblem(from, to) {
    var a = swapCellValue(from), b = swapCellValue(to);
    if (!a || !b) return '交換先のセルを選択してください';
    if (cellMode === 'names' && (!a.part || a.part !== b.part)) return '名前だけの入れ替えは同じパート同士で行ってください';
    return '';
  }

  function swapCells(from, to) {
    if (!canSwap() || sameCell(from, to)) return false;
    var problem = swapProblem(from, to);
    if (problem) { toast(problem); setSwapHint(problem); return false; }
    var a = swapCellValue(from), b = swapCellValue(to);
    var whole = cellMode === 'whole';
    var same = whole ? JSON.stringify(a) === JSON.stringify(b) : (a.name || '') === (b.name || '') && (a.memberKey || '') === (b.memberKey || '');
    if (same) {
      resetSwapGesture();
      toast('交換しても内容が変わらないため、変更していません');
      return false;
    }
    pushUndo(whole ? 'セルを入れ替え' : '名前を入れ替え', true);
    if (whole) {
      grid[from.row][from.col] = b;
      grid[to.row][to.col] = a;
    } else {
      // 表示名だけではなく内部のメンバーIDも一緒に移す。
      ['name', 'memberKey'].forEach(function (field) {
        var aHas = Object.prototype.hasOwnProperty.call(a, field);
        var bHas = Object.prototype.hasOwnProperty.call(b, field);
        var tmp = a[field];
        if (bHas) a[field] = b[field]; else delete a[field];
        if (aHas) b[field] = tmp; else delete b[field];
      });
    }
    selectedCells = [];
    activeSwatch = '';
    resetSwapGesture();
    updateMemberCounts();
    renderStage();
    toast(whole ? 'セルを入れ替えました' : '名前を入れ替えました');
    return true;
  }

  function chooseSwapCell(ref) {
    if (!canSwap() || !swapCellValue(ref)) return;
    if (!swapPending) {
      if (cellMode === 'names' && !swapCellValue(ref).part) {
        toast('名前だけの入れ替えには、パート設定済みのセルを選択してください');
        return;
      }
      swapPending = ref;
      markSwapCells(ref, null);
      updateCellModeUI();
    } else if (sameCell(swapPending, ref)) {
      resetSwapGesture();
    } else {
      var from = swapPending;
      if (!swapCells(from, ref) && swapPending) markSwapCells(from, ref);
    }
  }

  function initCellSwapControls() {
    var bar = $('cellOperationBar'), canvas = $('stageCanvas');
    bar.querySelectorAll('[data-cell-mode]').forEach(function (btn) {
      btn.addEventListener('click', function () { setCellMode(btn.dataset.cellMode); });
    });
    canvas.addEventListener('pointerdown', function (e) {
      if (!canSwap() || swapDrag || e.button !== 0 || e.isPrimary === false) return;
      var from = swapCellRef(e.target);
      if (!from) return;
      e.preventDefault();
      swapDrag = { id: e.pointerId, from: from, x: e.clientX, y: e.clientY, moved: false };
      try { canvas.setPointerCapture(e.pointerId); } catch (_) {}
      markSwapCells(swapPending || from, swapPending ? from : null);
    });
    canvas.addEventListener('pointermove', function (e) {
      var drag = swapDrag;
      if (!drag || drag.id !== e.pointerId || !canSwap()) return;
      if (Math.hypot(e.clientX - drag.x, e.clientY - drag.y) < 6 && !drag.moved) return;
      if (!drag.moved) { drag.moved = true; swapPending = null; }
      e.preventDefault();
      var to = swapRefAt(e.clientX, e.clientY);
      markSwapCells(drag.from, to);
      setSwapHint(to && !sameCell(drag.from, to) ? (swapProblem(drag.from, to) || '交換先：' + cellDescription(to) + '。ここで離すと入れ替えます。') : '交換先のセルまでドラッグしてください。');
    });
    canvas.addEventListener('pointerup', function (e) {
      var drag = swapDrag;
      if (!drag || drag.id !== e.pointerId) return;
      var to = swapRefAt(e.clientX, e.clientY);
      var moved = drag.moved || Math.hypot(e.clientX - drag.x, e.clientY - drag.y) >= 6;
      endSwapDrag();
      if (!canSwap()) { resetSwapGesture(); return; }
      if (moved) {
        resetSwapGesture();
        if (to && !sameCell(drag.from, to)) swapCells(drag.from, to);
      } else if (sameCell(drag.from, to)) {
        chooseSwapCell(to);
        if (swapPending) markSwapCells(swapPending, sameCell(swapPending, to) ? null : to);
      } else { resetSwapGesture(); }
    });
    function cancelPointer(e) {
      if (swapDrag && swapDrag.id === e.pointerId) resetSwapGesture();
    }
    canvas.addEventListener('pointercancel', cancelPointer);
    canvas.addEventListener('lostpointercapture', cancelPointer);
    canvas.addEventListener('keydown', function (e) {
      if (!canSwap()) return;
      var ref = swapCellRef(e.target);
      if (ref && (e.key === 'Enter' || e.key === ' ')) {
        e.preventDefault();
        chooseSwapCell(ref);
      }
    });
    document.addEventListener('keydown', function (e) {
      if (e.key === 'Escape' && canSwap() && (swapPending || swapDrag)) {
        resetSwapGesture();
        e.preventDefault();
      }
    });
    window.addEventListener('blur', function () { if (swapDrag) resetSwapGesture(); });
    updateCellModeUI();
  }

  /* ═══════════ Cell Interaction ═══════════ */
  function cellFromEvent(e) {
    var el = e.target.closest('.stage-cell');
    if (!el) return null;
    return { row: parseInt(el.dataset.row), col: parseInt(el.dataset.col) };
  }

  function addToSelection(row, col) {
    if (!selectedCells.some(function (s) { return s.row === row && s.col === col; })) {
      selectedCells.push({ row: row, col: col });
    }
  }

  // V63: selection styling is updated without rebuilding the whole stage.
  // This keeps a press-and-move selection alive even when cells already
  // contain parts or member controls.
  function refreshSelectionVisuals() {
    var canvas = $('stageCanvas');
    if (!canvas) return;
    canvas.querySelectorAll('.stage-cell').forEach(function (el) {
      var row = parseInt(el.dataset.row);
      var col = parseInt(el.dataset.col);
      var selected = selectedCells.some(function (s) { return s.row === row && s.col === col; });
      el.classList.toggle('selected', selected);
    });
    updateMemberCounts();
  }

  function onCellMouseDown(e) {
    var c = cellFromEvent(e);
    if (!c || e.button !== 0) return;

    // V64: the same press-and-move range selection works regardless of
    // whether the cell is empty, has a part, or already has a member name.
    // Controls inside populated cells start the same selection gesture; a
    // normal short click can still be used to operate the control itself.
    var onControl = e.target.classList.contains('member-select') || e.target.classList.contains('member-free-input');
    if (onControl) return; // control's mousedown handler starts the gesture

    e.preventDefault();
    isDragging = true;
    dragButton = 0;
    didDragSelection = false;
    mouseDownCellWasSelected = selectedCells.some(function (s) { return s.row === c.row && s.col === c.col; });
    addToSelection(c.row, c.col);
    refreshSelectionVisuals();
  }

  function onCellMouseEnter(e) {
    if (!isDragging) return;
    if (!(e.buttons & 1)) { onMouseUp(); return; }
    var c = cellFromEvent(e);
    if (!c) return;
    didDragSelection = true;
    addToSelection(c.row, c.col);
    refreshSelectionVisuals();
  }

  function onMouseUp() {
    isDragging = false;
    dragButton = null;
  }

  function onCellClick(e) {
    if (e.target.classList.contains('member-select') || e.target.classList.contains('member-free-input')) return;
    var c = cellFromEvent(e);
    if (!c) return;

    // If a palette swatch is active, apply it to the entire current selection.
    if (activeSwatch && selectedCells.length > 0) {
      applyPartToCells(activeSwatch);
      return;
    }

    // A drag already built the selection; do not toggle the final cell again.
    if (didDragSelection) {
      didDragSelection = false;
      mouseDownCellWasSelected = false;
      return;
    }

    // Normal click toggles one cell. mousedown already adds a newly clicked
    // cell so press-and-move selection can begin immediately. Remove it only
    // when it was already selected before this click began.
    if (mouseDownCellWasSelected) {
      selectedCells = selectedCells.filter(function (s) { return !(s.row === c.row && s.col === c.col); });
    } else {
      addToSelection(c.row, c.col);
    }
    mouseDownCellWasSelected = false;
    updateMemberCounts();
    renderStage();
  }

  function selectCellFromControl(e) {
    var row = parseInt(e.target.dataset.row);
    var col = parseInt(e.target.dataset.col);
    if (isNaN(row) || isNaN(col)) return;

    // V64: pressing on the select/input area of a populated cell must also be
    // able to begin the same press-and-move range selection as an empty cell.
    // Do not preventDefault here: a short press/click still needs to open the
    // name selector or focus the free-text input.
    if (e.button === 0) {
      isDragging = true;
      dragButton = 0;
      didDragSelection = false;
      addToSelection(row, col);
      refreshSelectionVisuals();
    }

    if (e.target.classList.contains('member-free-input')) {
      e.target.focus();
      e.target.setSelectionRange(e.target.value.length, e.target.value.length);
    }
  }

  function onMemberSelect(e) {
    var row = parseInt(e.target.dataset.row);
    var col = parseInt(e.target.dataset.col);
    if (!grid[row] || !grid[row][col]) return;
    if (grid[row][col].name !== e.target.value) pushUndo('名前を変更');
    grid[row][col].name = e.target.value;
    var selectedMember = (members[grid[row][col].part] || []).find(function(m){ return m.display === e.target.value || m.name === e.target.value; });
    grid[row][col].memberKey = selectedMember ? memberKeyForMember(selectedMember) : '';
    updatePlacementCheck();
    var inp = e.target.parentElement.querySelector('.member-free-input');
    if (inp) inp.value = e.target.value;
    renderStage();
  }

  function onFreeInput(e) {
    var row = parseInt(e.target.dataset.row);
    var col = parseInt(e.target.dataset.col);
    if (!grid[row] || !grid[row][col]) return;
    if (grid[row][col].name !== e.target.value) pushUndo('名前を変更');
    grid[row][col].name = e.target.value;
    var typedMember = (members[grid[row][col].part] || []).find(function(m){ return normalizeCheckName(m.name) === normalizeCheckName(e.target.value); });
    grid[row][col].memberKey = typedMember ? memberKeyForMember(typedMember) : '';
    updatePlacementCheck();
    // Sync dropdown if the value matches an option
    var sel = e.target.parentElement.querySelector('.member-select');
    if (sel) {
      var opt = sel.querySelector('option[value="' + CSS.escape(e.target.value) + '"]');
      sel.value = opt ? e.target.value : '';
    }
    renderStage();
  }

  /* ═══════════ 03 Palette ═══════════ */
  function renderPalette() {
    var pal = $('palette');
    pal.innerHTML = '';
    for (var i = 0; i < parts.length; i++) {
      var p = parts[i];
      var item = document.createElement('div');
      item.className = 'swatch-item';
      var selClass = activeSwatch === p.id ? ' selected' : '';
      var bgStyle = 'background-color:' + safeStageColor(p.color) + ';' + getPatternCSS(safeStageColor(p.color), p.pattern);
      item.innerHTML =
        '<button class="swatch' + selClass + '" style="' + bgStyle + '" data-part="' + escHtml(p.id) + '" title="' + escHtml(p.id + ' ' + p.name + '：選択セルにこのパートを割り当てます。先に色を選んでからセルを指定することもできます。') + '">' + escHtml(p.id) + '</button>' +
        '<button class="swatch-edit" data-part="' + escHtml(p.id) + '" title="このパートの名前・色・模様を編集します。">✎</button>' +
        '<button class="swatch-remove" data-part="' + escHtml(p.id) + '" title="このパートを削除します。">×</button>';
      pal.appendChild(item);
    }
    pal.querySelectorAll('.swatch').forEach(function (btn) {
      btn.addEventListener('click', onSwatchClick);
    });
    pal.querySelectorAll('.swatch-edit').forEach(function (btn) {
      btn.addEventListener('click', onSwatchEdit);
    });
    pal.querySelectorAll('.swatch-remove').forEach(function (btn) {
      btn.addEventListener('click', onSwatchRemove);
    });
  }

  function onSwatchClick(e) {
    var part = e.target.dataset.part;
    if (activeSwatch === part) { activeSwatch = ''; }
    else { activeSwatch = part; }
    if (selectedCells.length > 0 && activeSwatch) {
      applyPartToCells(activeSwatch);
      return;
    }
    renderPalette();
  }

  function onSwatchEdit(e) {
    e.stopPropagation();
    var partId = e.target.dataset.part;
    var p = parts.find(function (x) { return x.id === partId; });
    if (!p) return;
    editingPartId = partId;
    $('customPartName').value = p.name;
    $('customPartColor').value = p.color;
    $('customPartPattern').value = p.pattern || 'solid';
    $('addCustomPart').textContent = '更新';
    $('addCustomPart').title = '編集中のパートの名前・色・模様を更新します。';
  }

  function onSwatchRemove(e) {
    e.stopPropagation();
    var partId = e.target.dataset.part;
    var p = parts.find(function (x) { return x.id === partId; });
    if (!p) return;

    var affectedCells = [];
    grid.forEach(function (row, ri) {
      row.forEach(function (c, ci) {
        if (c.part === partId) {
          affectedCells.push({ row: ri, col: ci, name: c.name || '' });
          c.part = '';
          c.name = '';
          c.memberKey = '';
        }
      });
    });

    deletedPartHistory.push({
      part: JSON.parse(JSON.stringify(p)),
      members: JSON.parse(JSON.stringify(members[partId] || [])),
      cells: affectedCells
    });

    parts = parts.filter(function (part) { return part.id !== partId; });
    autoPartOrder = (autoPartOrder || []).filter(function (id) { return id !== partId; });
    delete members[partId];
    if (activeSwatch === partId) activeSwatch = '';
    if (editingPartId === partId) cancelEdit();

    rebuildPartSelect();
    renderPalette();
    renderAutoPartOrder();
    updateMemberCounts();
    renderStage();
    toast('パートを削除しました。必要なら「削除したパートを復元」で戻せます');
  }

  function pruneDeletedPartHistory() {
    // 現在すでに存在するパートは「復元待ち」ではないため履歴から除外。
    // 例えば女声用にTBを削除した後、混声用の状態を読み込んでTBが復活した場合、
    // 復元ボタンや復元候補を表示しない。
    deletedPartHistory = deletedPartHistory.filter(function (record) {
      return record && record.part && !parts.some(function (p) { return p.id === record.part.id; });
    });
  }

  function handleRestorePart() {
    pruneDeletedPartHistory();
    if (deletedPartHistory.length === 0) {
      toast('復元できるパートがありません');
      updateMemberCounts();
      return;
    }
    // Restore the most recently deleted part for backwards compatibility.
    restoreDeletedPartAt(deletedPartHistory.length - 1);
  }

  function restoreDeletedPartAt(index) {
    pruneDeletedPartHistory();
    if (index < 0 || index >= deletedPartHistory.length) return;
    var record = deletedPartHistory[index];
    var partId = record.part.id;
    if (parts.some(function (p) { return p.id === partId; })) {
      toast('同じキーのパート「' + partId + '」がすでに存在します');
      return;
    }

    parts.push(record.part);
    members[partId] = record.members || [];

    (record.cells || []).forEach(function (saved) {
      if (grid[saved.row] && grid[saved.row][saved.col]) {
        grid[saved.row][saved.col].part = partId;
        grid[saved.row][saved.col].name = saved.name || '';
      }
    });

    // Remove exactly the restored record. This avoids the old stack-only
    // behaviour making it unclear which part is being restored.
    deletedPartHistory.splice(index, 1);
    if (activeSwatch === partId) activeSwatch = '';
    rebuildPartSelect();
    renderPalette();
    renderAutoPartOrder();
    updateMemberCounts();
    renderStage();
    toast('パート「' + partId + ' ' + record.part.name + '」を復元しました');
  }

  function renderDeletedPartsList() {
    var box = $('deletedPartsList');
    if (!box) return;
    pruneDeletedPartHistory();
    if (deletedPartHistory.length === 0) {
      box.innerHTML = '';
      return;
    }
    var html = '<div class="deleted-parts-title">削除したパート</div><div class="deleted-parts-buttons">';
    for (var i = deletedPartHistory.length - 1; i >= 0; i--) {
      var rec = deletedPartHistory[i];
      html += '<button type="button" class="restore-one" title="このパートを復元します。" data-history-index="' + i + '">' +
        escHtml(rec.part.id + ' ' + rec.part.name) + ' を復元</button>';
    }
    html += '</div>';
    box.innerHTML = html;
    box.querySelectorAll('.restore-one').forEach(function (btn) {
      btn.addEventListener('click', function () {
        restoreDeletedPartAt(parseInt(btn.dataset.historyIndex, 10));
      });
    });
  }

  function normalizeAutoPartOrder() {
    var valid = parts.map(function (p) { return p.id; });
    var next = [];
    (autoPartOrder || []).forEach(function (id) {
      if (valid.indexOf(id) >= 0 && next.indexOf(id) < 0) next.push(id);
    });
    valid.forEach(function (id) {
      if (next.indexOf(id) < 0) next.push(id);
    });
    autoPartOrder = next;
  }

  function renderAutoPartOrder() {
    var box = $('autoPartOrder');
    if (!box) return;
    normalizeAutoPartOrder();
    box.innerHTML = '';
    autoPartOrder.forEach(function (id, idx) {
      var part = parts.find(function (p) { return p.id === id; });
      if (!part) return;
      var item = document.createElement('div');
      item.className = 'auto-part-order-item';
      item.innerHTML = '<span class="auto-part-order-num">' + (idx + 1) + '</span>' +
        '<span class="auto-part-order-swatch" style="background:' + safeStageColor(part.color) + '"></span>' +
        '<span class="auto-part-order-name"><b>' + escHtml(part.id) + '</b> ' + escHtml(part.name) + '</span>' +
        '<button type="button" class="auto-part-order-up" title="自動配置の順番を1つ下手側へ移動します。"' + (idx === 0 ? ' disabled' : '') + '>←</button>' +
        '<button type="button" class="auto-part-order-down" title="自動配置の順番を1つ上手側へ移動します。"' + (idx === autoPartOrder.length - 1 ? ' disabled' : '') + '>→</button>';
      item.querySelector('.auto-part-order-up').addEventListener('click', function () {
        if (idx <= 0) return;
        var t = autoPartOrder[idx - 1];
        autoPartOrder[idx - 1] = autoPartOrder[idx];
        autoPartOrder[idx] = t;
        renderAutoPartOrder();
      });
      item.querySelector('.auto-part-order-down').addEventListener('click', function () {
        if (idx >= autoPartOrder.length - 1) return;
        var t = autoPartOrder[idx + 1];
        autoPartOrder[idx + 1] = autoPartOrder[idx];
        autoPartOrder[idx] = t;
        renderAutoPartOrder();
      });
      box.appendChild(item);
    });
  }

  function rebuildPartSelect() {
    var sel = $('partSelect');
    sel.innerHTML = '';
    parts.forEach(function (p) {
      var opt = document.createElement('option');
      opt.value = p.id;
      opt.textContent = p.id + ' ' + p.name;
      sel.appendChild(opt);
    });
  }

  function syncPartPatternUI() {
    var partId = $('partSelect').value;
    var p = parts.find(function (x) { return x.id === partId; });
    $('partPattern').value = p ? (p.pattern || 'solid') : 'solid';
  }

  function applyPartToSelection() {
    if (selectedCells.length === 0) { toast('先にセルを選択してください'); return; }
    applyPartToCells($('partSelect').value, $('partPattern').value);
  }

  function applyPartToCells(part, pattern) {
    var p = parts.find(function (x) { return x.id === part; });
    var targets = selectedCells.filter(function (s) { return grid[s.row] && grid[s.row][s.col]; });
    if (!p || !targets.length) return;
    var patternChanged = typeof pattern === 'string' && (p.pattern || 'solid') !== pattern;
    var cellsChanged = targets.some(function (s) {
      var cell = grid[s.row][s.col];
      return cell.part !== part || !!cell.name || !!cell.memberKey;
    });
    // 色ボタン、色を先に選ぶ操作、「適用」のどの場合も
    // 一括割当の直前を1回だけ記録する。選択のみ・変更なしは記録しない。
    if (cellsChanged || patternChanged) {
      pushUndo('パートを変更', true);
      if (typeof pattern === 'string') p.pattern = pattern;
      targets.forEach(function (s) {
        var cell = grid[s.row][s.col];
        cell.part = part;
        cell.name = '';
        cell.memberKey = '';
      });
    }
    selectedCells = [];
    activeSwatch = '';
    renderPalette();
    updateMemberCounts();
    renderStage();
  }

  function handleAddOrUpdatePart() {
    var name = $('customPartName').value.trim();
    var color = $('customPartColor').value;
    var pattern = $('customPartPattern').value;
    if (!name && !editingPartId) { toast('パート名を入力してください'); return; }

    if (editingPartId) {
      // Update existing part
      var p = parts.find(function (x) { return x.id === editingPartId; });
      if (p) {
        if (name) p.name = name;
        p.color = color;
        p.pattern = pattern;
      }
      cancelEdit();
      rebuildPartSelect();
      renderPalette();
      updateMemberCounts();
      renderStage();
      toast('パートを更新しました');
    } else {
      // Add new part
      var id = name.substring(0, 4).toUpperCase();
      if (parts.find(function (x) { return x.id === id; })) {
        toast('キー "' + id + '" は既に存在します。別の名前にしてください');
        return;
      }
      parts.push({ id: id, name: name, color: color, pattern: pattern });
      members[id] = [];
      normalizeAutoPartOrder();
      if (autoPartOrder.indexOf(id) < 0) autoPartOrder.push(id);
      $('customPartName').value = '';
      rebuildPartSelect();
      renderPalette();
      renderAutoPartOrder();
      updateMemberCounts();
      toast('パート "' + id + ' ' + name + '" を追加しました');
    }
  }

  function cancelEdit() {
    editingPartId = null;
    $('customPartName').value = '';
    $('customPartColor').value = '#c5b5e8';
    $('customPartPattern').value = 'solid';
    $('addCustomPart').textContent = '追加';
    $('addCustomPart').title = '入力した名前・色・模様で新しいパートを追加します。';
  }

  function handleDeselectAllCells() {
    if (selectedCells.length === 0) {
      toast('選択中のセルはありません');
      return;
    }
    selectedCells = [];
    activeSwatch = '';
    renderPalette();
    renderStage();
    toast('セルの選択を解除しました');
  }


  function handleClearSelectedCells() {
    if (selectedCells.length === 0) {
      toast('先にセルを選択してください');
      return;
    }
    pushUndo('セルをクリア');
    var count = selectedCells.length;
    selectedCells.forEach(function (s) {
      if (grid[s.row] && grid[s.row][s.col]) {
        grid[s.row][s.col].part = '';
        grid[s.row][s.col].name = '';
        grid[s.row][s.col].memberKey = '';
      }
    });
    selectedCells = [];
    activeSwatch = '';
    renderPalette();
    updateMemberCounts();
    renderStage();
    toast(count + '個のセルをクリアしました');
  }


  /* ═══════════ 04 Placement ═══════════ */
  function handleAutoPlace() {
    if (grid.length === 0) { toast('先にレイアウトを作成してください'); return; }
    var total = Object.values(members).flat().length;
    if (total === 0) { toast('先にメンバーを読み込んでください'); return; }
    pushUndo('自動配置');

    var hasAnyPart = grid.some(function (row) { return row.some(function (c) { return c.part; }); });

    // パートがまだ一つも決まっていない場合は、まずパートだけを自動配置。
    // この1回目では名前を入れず、利用者がパート位置を確認・調整できるようにする。
    if (!hasAnyPart) {
      autoAssignParts(false);
      renderStage();
      updateMemberCounts();
      updatePlacementCheck();
      toast('パートを自動配置しました。位置を確認・調整してから、もう一度「自動配置」を押してください');
      return;
    }

    // すでにパート位置が決まっている場合は、そのパート配置を維持したまま名前だけを自動配置する。
    var song = getActiveSong();
    var useVoice = !!(song && song.applyToStage && Object.keys(song.assignments || {}).length);
    if (useVoice) {
      autoPlaceWithVoices(song);
    } else {
      autoPlaceByPart();
    }
    renderStage();
    updateMemberCounts();
    updatePlacementCheck();
    toast(useVoice ? '声部を考慮して自動配置しました' : '自動配置完了');
  }

  function autoPlaceByPart() {
    var partKeys = Object.keys(members);
    for (var pi = 0; pi < partKeys.length; pi++) {
      var part = partKeys[pi];
      if (members[part].length === 0) continue;
      var sorted = members[part].slice().sort(function (a, b) {
        var fa = a.front ? 0 : 1, fb = b.front ? 0 : 1;
        if (fa !== fb) return fa - fb;
        return (a.height || 999) - (b.height || 999);
      });
      var positions = [];
      for (var r = 0; r < grid.length; r++) for (var c = 0; c < grid[r].length; c++) if (grid[r][c].part === part) positions.push({ r:r,c:c });
      positions.sort(function(a,b){ return a.r-b.r || a.c-b.c; });
      for (var k=0;k<Math.min(sorted.length,positions.length);k++) {
        var cell=grid[positions[k].r][positions[k].c];
        cell.name=sorted[k].display; cell.memberKey=memberKeyForMember(sorted[k]);
      }
    }
  }

  function autoPlaceWithVoices(song) {
    for (var r=0;r<grid.length;r++) for (var c=0;c<grid[r].length;c++) { grid[r][c].name=''; grid[r][c].memberKey=''; }
    var assigned = allCurrentMembers().filter(function(m){ return Object.prototype.hasOwnProperty.call(song.assignments, memberKeyForMember(m)); });
    var unassigned = allCurrentMembers().filter(function(m){ return !Object.prototype.hasOwnProperty.call(song.assignments, memberKeyForMember(m)); });
    var reverse = song.voiceOrder === 'kami-to-shimo';
    var used = {};

    // 声部順を最優先。まず各所属パート内で「声部→列→前列→身長」の順に並べ、
    // 左から右（または右から左）へ割り当てることで、③が②より下手へ逆転することを防ぐ。
    parts.forEach(function(part){
      var plist = assigned.filter(function(m){ return m.part === part.id; });
      var positions=[];
      for(var r=0;r<grid.length;r++) for(var c=0;c<grid[r].length;c++) if(grid[r][c].part===part.id) positions.push({r:r,c:c});
      positions.sort(function(a,b){ return (reverse ? b.c-a.c : a.c-b.c) || a.r-b.r; });
      plist.sort(function(a,b){
        var va=song.assignments[memberKeyForMember(a)], vb=song.assignments[memberKeyForMember(b)];
        if(va!==vb) return reverse ? vb-va : va-vb;
        var fa=a.front?0:1, fb=b.front?0:1; if(fa!==fb)return fa-fb;
        return (a.height||999)-(b.height||999);
      });
      for(var i=0;i<Math.min(plist.length,positions.length);i++){
        var pos=positions[i], m=plist[i], key=pos.r+','+pos.c;
        used[key]=true; grid[pos.r][pos.c].name=m.display; grid[pos.r][pos.c].memberKey=memberKeyForMember(m);
      }
    });

    // 声部未割当者は従来のパート優先配置。声部割当者の位置は動かさない。
    unassigned.forEach(function(m){
      var best=null,bestScore=Infinity;
      for(var r=0;r<grid.length;r++)for(var c=0;c<grid[r].length;c++){
        if(used[r+','+c] || grid[r][c].part!==m.part)continue;
        var score=(m.front?r*0.2:r*1.5)+c*0.01;
        if(score<bestScore){bestScore=score;best={r:r,c:c};}
      }
      if(best){used[best.r+','+best.c]=true;grid[best.r][best.c].name=m.display;grid[best.r][best.c].memberKey=memberKeyForMember(m);}
    });
  }

  function autoAssignParts(randomize) {
    var totalCells = grid.reduce(function (s, r) { return s + r.length; }, 0);
    normalizeAutoPartOrder();

    // パートごとの人数を取得。自動配置では「下手→上手」の順を
    // 横方向のまとまりとして扱い、各段にほぼ同じ比率で配分する。
    var partCounts = autoPartOrder.map(function (partId) {
      return { id: partId, count: (members[partId] || []).length };
    }).filter(function (x) { return x.count > 0; });
    var totalMembers = partCounts.reduce(function (s, x) { return s + x.count; }, 0);

    // セル数よりメンバーが多い場合は先頭から収まる人数だけを対象にする。
    var targetTotal = Math.min(totalCells, totalMembers);
    if (targetTotal <= 0) {
      for (var zr = 0; zr < grid.length; zr++) for (var zc = 0; zc < grid[zr].length; zc++) {
        grid[zr][zc].part = ''; grid[zr][zc].name = ''; grid[zr][zc].memberKey = '';
      }
      return;
    }

    // 超過分を比例縮小（通常は発生しないが、安全のため）。
    if (totalMembers > targetTotal) {
      var remainTarget = targetTotal;
      partCounts.forEach(function (x, idx) {
        if (idx === partCounts.length - 1) x.use = remainTarget;
        else {
          x.use = Math.min(x.count, Math.floor(x.count * targetTotal / totalMembers));
          remainTarget -= x.use;
        }
      });
    } else {
      partCounts.forEach(function (x) { x.use = x.count; });
    }

    // 各パートを各段へできるだけ均等に配分する。
    // 例えば S=13 / M=13 / A=15、4段なら
    // S=3,3,3,4 / M=3,3,3,4 / A=4,4,4,3 となり、
    // 各段は SSSMMMAAAA… のような横方向の連続ブロックになる。
    var rowCountsByPart = partCounts.map(function (x) {
      var base = Math.floor(x.use / grid.length);
      var rem = x.use % grid.length;
      return { base: base, rem: rem, counts: new Array(grid.length).fill(base) };
    });
    // 各パートの基本人数を各段へ入れた状態から、端数を配る。
    var remaining = partCounts.map(function (x) { return x.use; });
    var totalRemaining = remaining.reduce(function (a, b) { return a + b; }, 0);
    var rowLoad = new Array(grid.length).fill(0);
    // 基本人数を先に各段へ加えた後で端数を配る必要があるため、上の処理を再計算。
    rowLoad = new Array(grid.length).fill(0);
    rowCountsByPart.forEach(function (pc) {
      for (var rr2 = 0; rr2 < grid.length; rr2++) rowLoad[rr2] += pc.base;
    });
    rowCountsByPart.forEach(function (pc) {
      // base以外を一旦外し、端数を再配置
      pc.counts = new Array(grid.length).fill(pc.base);
    });
    var extrasByRow = new Array(grid.length).fill(0);
    rowCountsByPart.forEach(function (pc) {
      for (var e2 = 0; e2 < pc.rem; e2++) {
        var bestRow2 = 0, bestScore2 = -Infinity;
        for (var rr3 = 0; rr3 < grid.length; rr3++) {
          var room2 = grid[rr3].length - rowLoad[rr3] - extrasByRow[rr3];
          if (room2 <= 0) continue;
          var score2 = room2 * 1000 - rr3;
          if (score2 > bestScore2) { bestScore2 = score2; bestRow2 = rr3; }
        }
        pc.counts[bestRow2]++;
        extrasByRow[bestRow2]++;
      }
    });

    for (var r = 0; r < grid.length; r++) {
      var capacity = grid[r].length;
      var rowCounts = rowCountsByPart.map(function (pc) { return pc.counts[r]; });

      // 残数から引き、段の左（下手）→右（上手）へ連続配置。
      var c = 0;
      for (var pi2 = 0; pi2 < partCounts.length; pi2++) {
        var n = Math.min(rowCounts[pi2], remaining[pi2]);
        for (var k = 0; k < n && c < capacity; k++, c++) {
          grid[r][c].part = partCounts[pi2].id;
          grid[r][c].name = '';
          grid[r][c].memberKey = '';
        }
        remaining[pi2] -= n;
      }
      // 残ったセルは空席。
      while (c < capacity) {
        grid[r][c].part = '';
        grid[r][c].name = '';
        grid[r][c].memberKey = '';
        c++;
      }
      totalRemaining = remaining.reduce(function (a, b) { return a + b; }, 0);
    }
  }

  function handleRandomPlace() {
    if (grid.length === 0) { toast('先にレイアウトを作成してください'); return; }
    var total = Object.values(members).flat().length;
    if (total === 0) { toast('先にメンバーを読み込んでください'); return; }
    pushUndo('ランダム配置');

    // ランダム配置では「自動配置のパート順」は使わない。
    // 目的は、パートをできるだけ隣り合わせにせず、全体をばらけさせること。
    // 「前列優先」の人だけは最前列（row 0）へ優先して入れる。
    for (var cr = 0; cr < grid.length; cr++) {
      for (var cc = 0; cc < grid[cr].length; cc++) {
        grid[cr][cc].part = '';
        grid[cr][cc].name = '';
        grid[cr][cc].memberKey = '';
      }
    }

    var allMems = allCurrentMembers().slice();
    shuffle(allMems);

    // 人数が席数を超える場合でも、前列指定者をなるべく優先する。
    // 先に前列指定者を確保してから、残りをランダムに選ぶ。
    var allCells = [];
    for (var r = 0; r < grid.length; r++) {
      for (var c = 0; c < grid[r].length; c++) allCells.push({ r:r, c:c });
    }

    // 人数より席が多い場合、空席は「列の途中」に作らない。
    // 最上段（gridの最後の段）の左右端から内側へ、次にその一つ前の段…の順で空席にする。
    // これにより、できるだけ最上段の端に空席が集まり、着席者の間に穴ができにくい。
    var emptyCount = Math.max(0, allCells.length - Math.min(allMems.length, allCells.length));
    var reservedEmpty = {};
    for (var er = grid.length - 1; er >= 0 && emptyCount > 0; er--) {
      var width = grid[er].length;
      for (var step = 0; step < width && emptyCount > 0; step++) {
        var ec = (step % 2 === 0) ? Math.floor(step / 2) : (width - 1 - Math.floor(step / 2));
        var ek = er + ',' + ec;
        if (!reservedEmpty[ek]) {
          reservedEmpty[ek] = true;
          emptyCount--;
        }
      }
    }
    var cells = allCells.filter(function(cell){ return !reservedEmpty[cell.r + ',' + cell.c]; });

    if (allMems.length > cells.length) {
      var allFront = allMems.filter(function(m) { return !!m.front; });
      var allOther = allMems.filter(function(m) { return !m.front; });
      shuffle(allFront);
      shuffle(allOther);
      allMems = allFront.slice(0, Math.min(allFront.length, cells.length)).concat(
        allOther.slice(0, Math.max(0, cells.length - Math.min(allFront.length, cells.length)))
      );
    }

    var frontMems = allMems.filter(function(m) { return !!m.front; });
    var otherMems = allMems.filter(function(m) { return !m.front; });
    shuffle(frontMems);
    shuffle(otherMems);

    var row0 = [];
    for (var c0 = 0; c0 < (grid[0] ? grid[0].length : 0); c0++) {
      if (!reservedEmpty['0,' + c0]) row0.push({r:0,c:c0});
    }

    // 前列指定者を最前列へ。前列内でも同じパートが隣り合わないようにする。
    var frontCount = Math.min(frontMems.length, row0.length);
    var frontPool = frontMems.slice();
    var placedFront = [];
    for (var fp = 0; fp < frontCount; fp++) {
      var bestIdx = 0, bestScore = Infinity;
      for (var fi = 0; fi < frontPool.length; fi++) {
        var fm = frontPool[fi];
        var score = 0;
        if (placedFront.length && placedFront[placedFront.length - 1].part === fm.part) score += 10000;
        // 近い位置ほど同パートを避ける。完全一致だけでなく距離も軽く評価する。
        for (var pj = 0; pj < placedFront.length; pj++) {
          if (placedFront[pj].part === fm.part) {
            var dist = placedFront.length - pj;
            score += Math.max(0, 8 - dist);
          }
        }
        score += Math.random() * 0.5;
        if (score < bestScore) { bestScore = score; bestIdx = fi; }
      }
      var chosenFront = frontPool.splice(bestIdx, 1)[0];
      placedFront.push(chosenFront);
      var frontCell = row0[fp];
      frontCell.member = chosenFront;
    }

    // 残りの前列指定者は通常メンバーと一緒に、残りの席へ入れる。
    var remainingMems = frontPool.concat(otherMems);
    shuffle(remainingMems);

    var occupied = {};
    for (var ri = 0; ri < placedFront.length; ri++) {
      var fc = row0[ri];
      occupied[fc.r + ',' + fc.c] = true;
      fc.member = placedFront[ri];
    }

    var remainingCells = cells.filter(function(cell) { return !occupied[cell.r + ',' + cell.c]; });
    // セル順自体もランダムにして、特定の段・列へ偏りにくくする。
    shuffle(remainingCells);

    // 「その席の上下左右に同じパートが少ない」候補を優先する。
    // 完全最適化ではなく、ランダム性を残した貪欲法にして毎回少し違う配置にする。
    var unplaced = remainingMems.slice();
    var placedMembers = [];
    for (var ci = 0; ci < remainingCells.length && unplaced.length; ci++) {
      var cellPos = remainingCells[ci];
      var bestMemberIdx = 0, bestMemberScore = Infinity;

      for (var mi = 0; mi < unplaced.length; mi++) {
        var m = unplaced[mi];
        var score = 0;
        var neighbors = [
          {r:cellPos.r, c:cellPos.c-1},
          {r:cellPos.r, c:cellPos.c+1},
          {r:cellPos.r-1, c:cellPos.c},
          {r:cellPos.r+1, c:cellPos.c}
        ];
        for (var ni = 0; ni < neighbors.length; ni++) {
          var nb = neighbors[ni];
          if (nb.r < 0 || nb.r >= grid.length || nb.c < 0 || nb.c >= grid[nb.r].length) continue;
          var nbCell = grid[nb.r][nb.c];
          if (nbCell && nbCell.part === m.part) score += 1000;
          else if (nbCell && nbCell.part) score += 1;
        }

        // 同じパートがすでに近くに連続している場合も避ける。
        for (var pp = 0; pp < placedMembers.length; pp++) {
          if (placedMembers[pp].member.part !== m.part) continue;
          var d = Math.abs(placedMembers[pp].cell.r - cellPos.r) + Math.abs(placedMembers[pp].cell.c - cellPos.c);
          if (d === 1) score += 5000;
          else if (d === 2) score += 30;
          else if (d === 3) score += 5;
        }
        score += Math.random() * 20;
        if (score < bestMemberScore) {
          bestMemberScore = score;
          bestMemberIdx = mi;
        }
      }

      var chosen = unplaced.splice(bestMemberIdx, 1)[0];
      var target = grid[cellPos.r][cellPos.c];
      target.part = chosen.part;
      target.name = chosen.display;
      target.memberKey = memberKeyForMember(chosen);
      placedMembers.push({member:chosen, cell:cellPos});
    }

    // 最前列指定者を実際にセルへ反映。
    for (var oi = 0; oi < placedFront.length; oi++) {
      var frontCell2 = row0[oi];
      var frontMember2 = placedFront[oi];
      var targetFront = grid[frontCell2.r][frontCell2.c];
      targetFront.part = frontMember2.part;
      targetFront.name = frontMember2.display;
      targetFront.memberKey = memberKeyForMember(frontMember2);
    }

    renderStage();
    updateMemberCounts();
    updatePlacementCheck();
    toast('パートをできるだけばらけさせてランダム配置しました');
  }

  function shuffle(arr) {
    for (var i = arr.length - 1; i > 0; i--) {
      var j = Math.floor(Math.random() * (i + 1));
      var tmp = arr[i]; arr[i] = arr[j]; arr[j] = tmp;
    }
  }

  /* ═══════════ 曲別声部（追加機能） ═══════════ */
  function voiceCircle(n) {
    var chars = ['①','②','③','④','⑤','⑥','⑦','⑧','⑨','⑩','⑪','⑫','⑬','⑭','⑮','⑯'];
    return chars[n - 1] || String(n);
  }

  function normalizeSongVoiceData(data) {
    var d = data && typeof data === 'object' ? JSON.parse(JSON.stringify(data)) : {};
    if (!Array.isArray(d.songs)) d.songs = [];
    d.songs = d.songs.map(function(song, si){
      song = song || {};
      if (!song.id) song.id = 'song_' + Date.now() + '_' + si;
      if (!song.name) song.name = '曲' + (si + 1);
      song.voiceCount = Math.max(1, Math.min(16, parseInt(song.voiceCount) || 5));
      if (!Array.isArray(song.voiceNames)) song.voiceNames = [];
      while (song.voiceNames.length < song.voiceCount) song.voiceNames.push(voiceCircle(song.voiceNames.length + 1));
      song.voiceNames = song.voiceNames.slice(0, song.voiceCount);
      for (var vi = 0; vi < song.voiceNames.length; vi++) if (!song.voiceNames[vi]) song.voiceNames[vi] = voiceCircle(vi + 1);
      if (!song.assignments || typeof song.assignments !== 'object') song.assignments = {};
      if (song.applyToStage == null) song.applyToStage = !!d.showOnStage;
      song.applyToStage = !!song.applyToStage;
      if (!song.voiceOrder) song.voiceOrder = 'shimo-to-kami';
      if (!Array.isArray(song.voiceColors)) song.voiceColors = [];
      var defaultColors=['#e06a91','#f28fb2','#f28a30','#f2cf3a','#9bcf3f','#79b7d8','#9b83c4','#6fbf9f','#d99b63','#8c8c8c','#c76f9f','#5f9ea0','#b58b5a','#7f9f4f','#a47fc1','#6b7280'];
      // v41: ①の旧既定色（濃いピンク）を、Excelで文字が見やすい少し明るい色へ移行
      if (song.voiceColors[0] === '#d83b75') song.voiceColors[0] = defaultColors[0];
      while(song.voiceColors.length < song.voiceCount) song.voiceColors.push(defaultColors[song.voiceColors.length] || '#c5b5e8');
      song.voiceColors = song.voiceColors.slice(0,song.voiceCount);
      if (!song.partPatterns || typeof song.partPatterns !== 'object') song.partPatterns = {};
      ['S','M','A','T','B'].forEach(function(pid){ if(!song.partPatterns[pid]) song.partPatterns[pid] = (pid==='S'?'vertical':pid==='M'?'check':pid==='A'?'diagonal':'solid'); });
      if (song.linkPatternName == null) song.linkPatternName = true;
      return song;
    });
    if (!d.activeSongId || !d.songs.some(function(s){ return s.id === d.activeSongId; })) d.activeSongId = d.songs.length ? d.songs[0].id : null;
    d.showOnStage = !!d.showOnStage;
    return d;
  }

  function getActiveSong() {
    songVoiceData = normalizeSongVoiceData(songVoiceData);
    return songVoiceData.songs.find(function(s){ return s.id === songVoiceData.activeSongId; }) || null;
  }

  function syncActiveSongNameToPattern(){
    var s=getActiveSong();
    if(s && s.linkPatternName){
      $('patternName').value=s.name || $('patternName').value;
      if(currentPattern>=0 && patterns[currentPattern]) patterns[currentPattern].name=s.name || patterns[currentPattern].name;
      renderPatternTabs();
    }
  }

  function memberKeyForMember(m) { return (m && m.memberId) ? m.memberId : checkMemberKey(m.part, m.name); }

  function migrateLegacyVoiceAssignments(data) {
    data=normalizeSongVoiceData(data);
    ensureMemberIdentities(members); computeDisplayNames();
    var all=allCurrentMembers();
    data.songs.forEach(function(song){
      var old=song.assignments||{}, next={};
      Object.keys(old).forEach(function(k){
        if(k.indexOf('MID|')===0){ next[k]=old[k]; return; }
        var matches=all.filter(function(m){ return checkMemberKey(m.part,m.name)===k; });
        // 旧形式は同姓同名を区別できなかったため、一意に特定できる場合だけ移行する。
        if(matches.length===1) next[memberKeyForMember(matches[0])]=old[k];
      });
      song.assignments=next;
    });
    return data;
  }

  function getVoiceIndexForCell(cell) {
    var song = getActiveSong();
    if (!song || !cell || !cell.name || !song.applyToStage) return null;
    var key = cell.memberKey;
    if (!key) {
      var found = findMemberForPlacedCell(cell, members);
      if (found) key = memberKeyForMember(found);
    }
    if (!key || !Object.prototype.hasOwnProperty.call(song.assignments, key)) return null;
    var vi = song.assignments[key];
    return (vi == null || vi < 0 || vi >= song.voiceCount) ? null : vi;
  }

  function voiceColor(index) {
    var s=getActiveSong();
    if(s && s.voiceColors && s.voiceColors[index]) return s.voiceColors[index];
    return '#c5b5e8';
  }

  function getVoiceVisualForCell(cell) {
    var song = getActiveSong();
    var vi = getVoiceIndexForCell(cell);
    if (!song || vi == null) return null;
    var p = getPartInfo(cell.part);
    var partId = cell.part || '';
    var pattern = 'solid';
    if (song.partPatterns && song.partPatterns[partId]) pattern = song.partPatterns[partId];
    else if (partId === 'S') pattern = 'vertical';
    else if (partId === 'M') pattern = 'check';
    else if (partId === 'A') pattern = 'diagonal';
    else if (p && p.pattern && p.pattern !== 'solid') pattern = p.pattern;
    return { color: voiceColor(vi), pattern: pattern, index: vi, label: song.voiceNames[vi] || voiceCircle(vi + 1) };
  }

  function getVoiceBadgeForCell(cell) {
    var v = getVoiceVisualForCell(cell);
    return v ? v.label : '';
  }

  function allCurrentMembers() {
    var out = [];
    parts.forEach(function(p){ (members[p.id] || []).forEach(function(m){ out.push(m); }); });
    return out;
  }

  function openSongVoiceModal() {
    songVoiceData = normalizeSongVoiceData(songVoiceData);
    renderSongVoiceModal();
    $('songVoiceModal').style.display = 'flex';
  }

  function closeSongVoiceModal() {
    $('songVoiceModal').style.display = 'none';
    renderStage();
  }

  function renderSongVoiceModal() {
    var modal = $('songVoiceModalBody');
    songVoiceData = normalizeSongVoiceData(songVoiceData);
    var song = getActiveSong();
    var html = '';
    html += '<div class="sv-toolbar"><div class="sv-song-row"><label>曲 <select id="svSongSelect">';
    songVoiceData.songs.forEach(function(s){ html += '<option value="' + escHtml(s.id) + '"' + (song && s.id === song.id ? ' selected' : '') + '>' + escHtml(s.name) + '</option>'; });
    html += '</select></label><button type="button" id="svAddSong" class="secondary" title="曲を追加し、その曲の声部設定を作成します。">曲を追加</button>';
    html += '<button type="button" id="svSaveSettings" class="secondary" title="曲別声部の設定をファイルに保存します。">声部設定を保存</button><button type="button" id="svLoadSettings" class="secondary" title="保存した曲別声部の設定ファイルを読み込みます。">声部設定を読込</button><input type="file" id="svLoadFile" accept=".json" style="display:none">';
    if (song) html += '<button type="button" id="svRenameSong" title="選択中の曲の名前を変更します。">曲名変更</button><button type="button" id="svDeleteSong" title="選択中の曲と声部設定を削除します。">曲を削除</button><label class="sv-link-name"><input type="checkbox" id="svLinkPatternName"'+(song.linkPatternName?' checked':'')+'> シート名と曲名を連動</label>';
    html += '</div>';
    if (!song) {
      html += '<div class="sv-empty">まず「曲を追加」してください。</div></div>';
      modal.innerHTML = html; bindSongVoiceModalEvents(); return;
    }
    html += '<div class="sv-voice-row"><label>声部数 <select id="svVoiceCount">';
    for (var n=1;n<=16;n++) html += '<option value="' + n + '"' + (n===song.voiceCount?' selected':'') + '>' + n + '声部</option>';
    html += '</select></label><label class="sv-stage-toggle"><input type="checkbox" id="svApplyToStage"' + (song.applyToStage?' checked':'') + '> ステージシートに声部を反映</label>';
    html += '<label>自動配置の声部順 <select id="svVoiceOrder"><option value="shimo-to-kami"' + (song.voiceOrder==='shimo-to-kami'?' selected':'') + '>下手 → 上手</option><option value="kami-to-shimo"' + (song.voiceOrder==='kami-to-shimo'?' selected':'') + '>上手 → 下手</option></select></label></div>';
    html += '<div class="sv-voice-names"><strong>声部名・色</strong>';
    for (var i=0;i<song.voiceCount;i++) html += '<label>' + voiceCircle(i+1) + '<input class="svVoiceName" data-index="' + i + '" value="' + escHtml(song.voiceNames[i] || voiceCircle(i+1)) + '"><input type="color" class="svVoiceColor" data-index="' + i + '" value="' + escHtml(song.voiceColors[i] || '#c5b5e8') + '" title="声部の色"></label>';
    html += '</div>';
    html += '<div class="sv-part-patterns"><strong>所属パートの模様</strong>';
    ['S','M','A','T','B'].forEach(function(pid){ var p=getPartInfo(pid); if(!p && !members[pid]) return; var cur=song.partPatterns[pid]||'solid'; html += '<label>' + pid + '<select class="svPartPattern" data-part="'+pid+'"><option value="solid"'+(cur==='solid'?' selected':'')+'>塗りつぶし</option><option value="vertical"'+(cur==='vertical'?' selected':'')+'>縦ストライプ</option><option value="check"'+(cur==='check'?' selected':'')+'>チェック</option><option value="diagonal"'+(cur==='diagonal'?' selected':'')+'>斜めストライプ</option></select></label>'; });
    html += '</div>';
    html += '<div class="sv-assign"><div class="sv-assign-head"><strong>メンバーを声部に割り当て</strong><span id="svSelectedCount">0名選択</span></div>';
    html += '<div class="sv-assign-controls"><select id="svAssignVoice">';
    for (var vi=0;vi<song.voiceCount;vi++) html += '<option value="' + vi + '">' + escHtml(song.voiceNames[vi] || voiceCircle(vi+1)) + '</option>';
    html += '</select><button type="button" id="svAssignSelected" class="primary" title="選択したメンバーを指定の声部に割り当てます。">選択メンバーを割り当て</button><button type="button" id="svClearSelected" title="選択したメンバーの声部割当を解除します。">選択を未割当</button><button type="button" id="svSelectAll" title="メンバー全員を選択します。">全員選択</button></div>';
    html += '<div class="sv-member-list">';
    parts.forEach(function(p){
      var list = members[p.id] || [];
      if (!list.length) return;
      html += '<div class="sv-part-group"><div class="sv-part-title"><span style="background:' + escHtml(p.color) + '">' + escHtml(p.id) + '</span> ' + escHtml(p.name) + '<button type="button" class="svSelectPart" title="このパートのメンバーをまとめて選択します。" data-part="' + escHtml(p.id) + '">このパート全員を選択</button></div>';
      list.forEach(function(m){
        var key = memberKeyForMember(m); var assigned = Object.prototype.hasOwnProperty.call(song.assignments,key) ? song.assignments[key] : -1;
        var voiceLabel = assigned >= 0 ? (song.voiceNames[assigned] || voiceCircle(assigned+1)) : '未割当';
        var voiceStyle = assigned >= 0 ? ' style="--sv-badge-color:' + escHtml(song.voiceColors[assigned] || '#c5b5e8') + '"' : '';
        html += '<label class="sv-member"><input type="checkbox" class="svMemberCheck" data-key="' + escHtml(key) + '"><span class="sv-member-main"><span class="sv-member-name">' + escHtml(m.display || m.name) + (m.nickname && m.display===m.nickname ? ' <small>('+escHtml(m.name)+')</small>' : '') + '</span><span class="sv-member-voice ' + (assigned >= 0 ? 'is-assigned' : 'is-unassigned') + '"' + voiceStyle + '>' + escHtml(voiceLabel) + '</span></span></label>';
      });
      html += '</div>';
    });
    html += '</div></div>';
    html += '<div class="sv-summary" id="svSummary"></div>';
    html += '</div>';
    modal.innerHTML = html;
    bindSongVoiceModalEvents();
    updateSongVoiceSummary();
  }

  function bindSongVoiceModalEvents() {
    var songSel=$('svSongSelect'); if(songSel) songSel.addEventListener('change',function(){ songVoiceData.activeSongId=this.value; renderSongVoiceModal(); });
    var add=$('svAddSong'); if(add) add.addEventListener('click',function(){
      pushUndo('曲別声部を追加');
      var id='song_'+Date.now(); var num=songVoiceData.songs.length+1;
      songVoiceData.songs.push({id:id,name:$('patternName').value.trim()||('曲'+num),voiceCount:5,voiceNames:['①','②','③','④','⑤'],voiceColors:['#e06a91','#f28fb2','#f28a30','#f2cf3a','#9bcf3f'],partPatterns:{S:'vertical',M:'check',A:'diagonal',T:'solid',B:'solid'},assignments:{},linkPatternName:true}); songVoiceData.activeSongId=id; renderSongVoiceModal();
    });
    var svSave=$('svSaveSettings'); if(svSave) svSave.addEventListener('click',function(){
      var payload={type:'StageSheetStudioSongVoice',version:1,songVoiceData:normalizeSongVoiceData(songVoiceData)};
      var blob=new Blob([JSON.stringify(payload,null,2)],{type:'application/json'});
      var link=document.createElement('a');
      link.download=exportFileName(($('patternName').value.trim()||'StageSheet')+'_声部設定','json');
      link.href=URL.createObjectURL(blob); link.click(); URL.revokeObjectURL(link.href);
      toast('声部設定をファイルに保存しました');
    });
    var svLoad=$('svLoadSettings'); if(svLoad) svLoad.addEventListener('click',function(){ var f=$('svLoadFile'); if(f){f.value='';f.click();} });
    var svLoadFile=$('svLoadFile'); if(svLoadFile) svLoadFile.addEventListener('change',function(){
      var file=this.files&&this.files[0]; if(!file)return;
      var reader=new FileReader(), epoch=webRestoreEpoch;
      reader.onload=function(){
        if(!webMayApply(epoch))return;
        try{
          var parsed=JSON.parse(reader.result);
          var incoming=parsed&&parsed.songVoiceData?parsed.songVoiceData:parsed;
          incoming=migrateLegacyVoiceAssignments(incoming);
          if(!incoming.songs || !Array.isArray(incoming.songs)) throw new Error('invalid');
          pushUndo('声部設定を読込');
          // 現在のメンバーに存在しない割当キーは除外し、過去メンバーの幽霊割当を防ぐ。
          var valid={}; allCurrentMembers().forEach(function(m){valid[memberKeyForMember(m)]=true;});
          incoming.songs.forEach(function(sg){ Object.keys(sg.assignments||{}).forEach(function(k){ if(!valid[k]) delete sg.assignments[k]; }); });
          songVoiceData=incoming;
          renderSongVoiceModal(); renderStage();
          toast('声部設定を読み込みました');
        }catch(err){ alert('声部設定ファイルを読み込めませんでした。'); }
      };
      reader.readAsText(file,'utf-8');
    });
    var ren=$('svRenameSong'); if(ren) ren.addEventListener('click',function(){ var s=getActiveSong(); if(!s)return; var v=prompt('曲名を入力してください',s.name); if(v&&v.trim()){pushUndo('曲名変更');s.name=v.trim(); if(s.linkPatternName){ $('patternName').value=v.trim(); if(currentPattern>=0 && patterns[currentPattern]) patterns[currentPattern].name=v.trim(); renderPatternTabs(); } renderSongVoiceModal();} });
    var del=$('svDeleteSong'); if(del) del.addEventListener('click',function(){ var s=getActiveSong(); if(!s)return; if(!confirm('「'+s.name+'」の曲別声部設定を削除しますか？'))return; pushUndo('曲別声部を削除'); songVoiceData.songs=songVoiceData.songs.filter(function(x){return x.id!==s.id;}); songVoiceData.activeSongId=songVoiceData.songs.length?songVoiceData.songs[0].id:null; renderSongVoiceModal(); });
    var cnt=$('svVoiceCount'); if(cnt) cnt.addEventListener('change',function(){ var s=getActiveSong(); if(!s)return; pushUndo('声部数変更'); var old=s.voiceCount; s.voiceCount=Math.max(1,Math.min(16,parseInt(this.value)||5)); while(s.voiceNames.length<s.voiceCount)s.voiceNames.push(voiceCircle(s.voiceNames.length+1)); s.voiceNames=s.voiceNames.slice(0,s.voiceCount); while(s.voiceColors.length<s.voiceCount)s.voiceColors.push('#c5b5e8'); s.voiceColors=s.voiceColors.slice(0,s.voiceCount); Object.keys(s.assignments).forEach(function(k){if(s.assignments[k]>=s.voiceCount)delete s.assignments[k];}); renderSongVoiceModal(); });
    var stage=$('svApplyToStage'); if(stage) stage.addEventListener('change',function(){ var s=getActiveSong(); if(!s)return; pushUndo('声部反映切替'); s.applyToStage=this.checked; renderStage(); });
    var order=$('svVoiceOrder'); if(order) order.addEventListener('change',function(){ var s=getActiveSong(); if(!s)return; pushUndo('声部配置順変更'); s.voiceOrder=this.value; renderStage(); });
    document.querySelectorAll('.svVoiceName').forEach(function(inp){ inp.addEventListener('change',function(){ var s=getActiveSong(); if(!s)return; pushUndo('声部名変更'); s.voiceNames[parseInt(this.dataset.index)]=this.value.trim()||voiceCircle(parseInt(this.dataset.index)+1); renderSongVoiceModal(); }); });
    document.querySelectorAll('.svVoiceColor').forEach(function(inp){ inp.addEventListener('change',function(){ var s=getActiveSong(); if(!s)return; pushUndo('声部色変更'); s.voiceColors[parseInt(this.dataset.index)]=this.value; renderStage(); }); });
    document.querySelectorAll('.svPartPattern').forEach(function(inp){ inp.addEventListener('change',function(){ var s=getActiveSong(); if(!s)return; pushUndo('声部模様変更'); s.partPatterns[this.dataset.part]=this.value; renderStage(); }); });
    var link=$('svLinkPatternName'); if(link) link.addEventListener('change',function(){ var s=getActiveSong(); if(!s)return; pushUndo('曲名連動変更'); s.linkPatternName=this.checked; if(this.checked){s.name=$('patternName').value.trim()||s.name; renderSongVoiceModal();} });
    var assign=$('svAssignSelected'); if(assign) assign.addEventListener('click',function(){ assignSelectedMembers(false); });
    var clear=$('svClearSelected'); if(clear) clear.addEventListener('click',function(){ assignSelectedMembers(true); });
    var all=$('svSelectAll'); if(all) all.addEventListener('click',function(){ document.querySelectorAll('.svMemberCheck').forEach(function(c){c.checked=true;}); updateSongVoiceSelectionCount(); });
    document.querySelectorAll('.svSelectPart').forEach(function(btn){ btn.addEventListener('click',function(){
      var pid=this.dataset.part;
      var group=this.closest('.sv-part-group');
      if(!group) return;
      var checks=Array.from(group.querySelectorAll('.svMemberCheck'));
      var allChecked=checks.length>0 && checks.every(function(c){return c.checked;});
      checks.forEach(function(c){c.checked=!allChecked;});
      this.textContent=allChecked ? 'このパート全員を選択' : 'このパート全員を解除';
      updateSongVoiceSelectionCount();
    }); });
    document.querySelectorAll('.svMemberCheck').forEach(function(c){c.addEventListener('change',updateSongVoiceSelectionCount);});
  }

  function updateSongVoiceSelectionCount(){ var n=document.querySelectorAll('.svMemberCheck:checked').length; var el=$('svSelectedCount'); if(el) el.textContent=n+'名選択'; }

  function assignSelectedMembers(clearOnly){
    var s=getActiveSong(); if(!s)return; var checks=Array.from(document.querySelectorAll('.svMemberCheck:checked')); if(!checks.length){toast('メンバーを選択してください');return;} pushUndo(clearOnly?'声部割当を解除':'声部を割り当て'); var vi=clearOnly?-1:parseInt($('svAssignVoice').value); checks.forEach(function(c){ if(vi<0) delete s.assignments[c.dataset.key]; else s.assignments[c.dataset.key]=vi; }); renderSongVoiceModal(); renderStage();
  }

  function updateSongVoiceSummary(){
    var el=$('svSummary'); var s=getActiveSong(); if(!el||!s)return;
    var counts=new Array(s.voiceCount).fill(0);
    var valid={}; allCurrentMembers().forEach(function(m){valid[memberKeyForMember(m)]=true;});
    Object.keys(s.assignments).forEach(function(k){var v=s.assignments[k];if(valid[k]&&v>=0&&v<s.voiceCount)counts[v]++;});
    var total=allCurrentMembers().length;
    var assignedTotal=counts.reduce(function(a,b){return a+b;},0);
    var unassigned=Math.max(0,total-assignedTotal);
    el.innerHTML='<div class="sv-summary-total"><strong>声部割当済み合計：</strong><b>'+assignedTotal+' / '+total+'名</b><span>未設定 '+unassigned+'名</span></div><div class="sv-summary-detail"><strong>各声部：</strong> '+counts.map(function(n,i){return escHtml(s.voiceNames[i]||voiceCircle(i+1))+' '+n+'名';}).join(' ／ ')+'</div>';
  }

  function buildSongVoiceSheet(data, memberMap) {
    data=normalizeSongVoiceData(data); var rows=[['曲','声部','所属パート','氏名']];
    var all=[]; Object.keys(memberMap||{}).forEach(function(pid){(memberMap[pid]||[]).forEach(function(m){all.push(m);});});
    data.songs.forEach(function(song){
      var by={}; Object.keys(song.assignments).forEach(function(k){by[k]=song.assignments[k];});
      all.forEach(function(m){var key=memberKeyForMember(m); var vi=Object.prototype.hasOwnProperty.call(by,key)?by[key]:-1; rows.push([song.name,vi>=0?(song.voiceNames[vi]||voiceCircle(vi+1)):'未割当',m.part,m.display || m.name]);});
    });
    var ws=XLSX.utils.aoa_to_sheet(rows); ws['!cols']=[{wch:18},{wch:12},{wch:12},{wch:22}]; return ws;
  }

  /* ═══════════ Export ═══════════ */
  function todayStr() {
    var d = new Date();
    return d.getFullYear() + String(d.getMonth() + 1).padStart(2, '0') + String(d.getDate()).padStart(2, '0');
  }

  function exportFileName(base, ext) {
    var safe = String(base || 'ステージシート');
    if (safe.normalize) safe = safe.normalize('NFC');
    safe = safe.replace(/[\\/:*?"<>|]/g, '＿').replace(/[. ]+$/g, '').trim() || 'ステージシート';
    return safe + '_' + todayStr() + '.' + ext;
  }

  function handleExportXlsx() {
    if (grid.length === 0) { toast('先にレイアウトを作成してください'); return; }
    var check = getPlacementCheck(grid, members);
    if (placementCheckHasIssues(check)) {
      var view = formatPlacementCheck(check);
      var proceed = confirm('配置チェックで問題が見つかりました。\n\n' + view.summary + '\n' +
        '未配置：' + check.missing.reduce(function(a,x){return a+x.count;},0) + '名\n' +
        '配置上の重複：' + check.duplicates.reduce(function(a,x){return a+x.count;},0) + '件\n' +
        '名簿の重複：' + check.rosterDuplicates.length + '件\n' +
        '名前なしセル：' + check.emptyNameCells.length + 'セル\n' +
        '名簿にない名前：' + check.unknownNames.length + '件\n\nこのままExcelを出力しますか？');
      if (!proceed) return;
    }
    var modal = $('xlsxModal');
    modal.style.display = 'flex';
    $('xlsxModalOk').onclick = function () {
      modal.style.display = 'none';
      var showLegend = $('xlsxLegend').checked;
      var wb = XLSX.utils.book_new();
      var ws = buildExcelSheet(null, showLegend);
      XLSX.utils.book_append_sheet(wb, ws, ($('patternName').value || '配置パターン').substring(0, 31));
      if ($('xlsxVoice') && $('xlsxVoice').checked && songVoiceData.songs.length) XLSX.utils.book_append_sheet(wb, buildSongVoiceSheet(songVoiceData, members), '曲別声部');
      XLSX.writeFile(wb, exportFileName($('patternName').value, 'xlsx'));
      toast('Excel出力完了');
    };
    $('xlsxModalCancel').onclick = function () {
      modal.style.display = 'none';
    };
  }

  // Same center rule used by the Excel exporter: center-aligned rows use their
  // own midpoint; left/right-aligned rows use the widest row's midpoint.
  function centerMarkForSeat(maxCols, cols, index, alignment) {
    var span = alignment === 'center' ? cols : maxCols;
    var pos = index + (alignment === 'right' ? maxCols - cols : 0);
    if (span % 2) return pos === Math.floor(span / 2) ? 'person' : '';
    if (pos === span / 2 - 1) return 'right';
    if (pos === span / 2) return 'left';
    return '';
  }

  function centerInfoForGrid() {
    var maxCols = 0;
    for (var r = 0; r < grid.length; r++) maxCols = Math.max(maxCols, grid[r].length);
    if (!maxCols) return { maxCols: 0, mode: 'none', index: -1 };
    if (maxCols % 2 === 0) return { maxCols: maxCols, mode: 'line', index: maxCols / 2 };
    return { maxCols: maxCols, mode: 'person', index: Math.floor(maxCols / 2) };
  }

  function applyCenterBorder(style, side) {
    style.border = style.border || {};
    style.border[side] = { style: 'thick', color: { rgb: 'FF0000' } };
  }

  function applyCenterToMergedCellStyles(styles, excelRow, xlCol, mode, personIndex, globalPersonIndex) {
    if (!$('centerMark').checked || mode === 'none') return;
    if (mode === 'person' && globalPersonIndex === personIndex) {
      applyCenterBorder(styles[XLSX.utils.encode_cell({ r: excelRow, c: xlCol })], 'top');
      applyCenterBorder(styles[XLSX.utils.encode_cell({ r: excelRow, c: xlCol })], 'bottom');
      applyCenterBorder(styles[XLSX.utils.encode_cell({ r: excelRow, c: xlCol })], 'left');
      applyCenterBorder(styles[XLSX.utils.encode_cell({ r: excelRow, c: xlCol })], 'right');
      applyCenterBorder(styles[XLSX.utils.encode_cell({ r: excelRow, c: xlCol + 1 })], 'top');
      applyCenterBorder(styles[XLSX.utils.encode_cell({ r: excelRow, c: xlCol + 1 })], 'bottom');
      applyCenterBorder(styles[XLSX.utils.encode_cell({ r: excelRow, c: xlCol + 1 })], 'left');
      applyCenterBorder(styles[XLSX.utils.encode_cell({ r: excelRow, c: xlCol + 1 })], 'right');
    } else if (mode === 'line') {
      if (globalPersonIndex === personIndex - 1) {
        applyCenterBorder(styles[XLSX.utils.encode_cell({ r: excelRow, c: xlCol })], 'right');
        applyCenterBorder(styles[XLSX.utils.encode_cell({ r: excelRow, c: xlCol + 1 })], 'right');
      } else if (globalPersonIndex === personIndex) {
        applyCenterBorder(styles[XLSX.utils.encode_cell({ r: excelRow, c: xlCol })], 'left');
        applyCenterBorder(styles[XLSX.utils.encode_cell({ r: excelRow, c: xlCol + 1 })], 'left');
      }
    }
  }

  function buildExcelSheet(titleOverride, showLegend) {
    if (showLegend === undefined) showLegend = true;
    var isFlat = $('flatFirst').checked;
    var numRows = grid.length;
    var maxCols = 0;
    for (var r = 0; r < grid.length; r++) if (grid[r].length > maxCols) maxCols = grid[r].length;
    var centerInfo = centerInfoForGrid();

    var data = [];
    var styles = {};
    var merges = [];
    var name = titleOverride || $('patternName').value || 'ステージ配置図';
    var xlFont = 'HG丸ｺﾞｼｯｸM-PRO';
    var dateStr = todayStr().replace(/(\d{4})(\d{2})(\d{2})/, '$1/$2/$3');
    var activeSongForLegend = getActiveSong();
    var voiceLegendMode = !!(activeSongForLegend && activeSongForLegend.applyToStage);
    var totalXlCols = 2 + maxCols * 2;
    if (showLegend && voiceLegendMode) totalXlCols = Math.max(totalXlCols, 34);

    data.push([name + '  ' + dateStr]);
    data.push([]);

    // Grid rows (back to front)
    for (var i = numRows - 1; i >= 0; i--) {
      var label = (i === 0 && isFlat) ? 'ベタ' : ((i + (isFlat ? 0 : 1)) + '段目');
      var cols = grid[i].length;
      var offset = (excelSeatStart(maxCols, cols) - 2) / 2;
      var rowData = new Array(totalXlCols).fill('');
      rowData[0] = label;
      for (var j = 0; j < cols; j++) {
        var cell = grid[i][j];
        rowData[excelSeatStart(maxCols, cols) + j * 2] = cell.name || cell.part || '';
      }
      data.push(rowData);

      var excelRow = data.length - 1;
      // Merge label (2 cells)
      merges.push({ s: { r: excelRow, c: 0 }, e: { r: excelRow, c: 1 } });
      var labelSt = {
        fill: { fgColor: { rgb: '0070C0' } },
        font: { name: xlFont, color: { rgb: 'FFFFFF' }, bold: true, sz: 9 },
        alignment: { horizontal: 'center', vertical: 'center' },
        border: xlBorder()
      };
      styles[XLSX.utils.encode_cell({ r: excelRow, c: 0 })] = labelSt;
      styles[XLSX.utils.encode_cell({ r: excelRow, c: 1 })] = JSON.parse(JSON.stringify(labelSt));

      for (var j = 0; j < cols; j++) {
        var cell = grid[i][j];
        var xlCol = excelSeatStart(maxCols, cols) + j * 2;
        merges.push({ s: { r: excelRow, c: xlCol }, e: { r: excelRow, c: xlCol + 1 } });
        var st = {
          alignment: { horizontal: 'center', vertical: 'center' },
          border: xlBorder(),
          font: { name: xlFont, sz: 10 }
        };
        var pi = getPartInfo(cell.part);
        var vv = getVoiceVisualForCell(cell);
        if (vv) {
          var xlVoicePattern = appPatternToExcel(vv.pattern);
          st.fill = { patternType: xlVoicePattern === 'solid' ? 'solid' : xlVoicePattern, fgColor: { rgb: vv.color.replace('#','').toUpperCase() }, bgColor: { rgb: 'FFFFFF' } };
        } else if (pi) {
          var xlPattern = appPatternToExcel(pi.pattern);
          if (xlPattern === 'solid') {
            st.fill = { fgColor: { rgb: pi.color.replace('#', '').toUpperCase() } };
          } else {
            st.fill = {
              patternType: xlPattern,
              fgColor: { rgb: pi.color.replace('#', '').toUpperCase() }
            };
          }
        }
        styles[XLSX.utils.encode_cell({ r: excelRow, c: xlCol })] = st;
        styles[XLSX.utils.encode_cell({ r: excelRow, c: xlCol + 1 })] = JSON.parse(JSON.stringify(st));
        applyCenterToMergedCellStyles(styles, excelRow, xlCol, seatAlignment() === 'center' ? (cols % 2 ? 'person' : 'line') : centerInfo.mode, seatAlignment() === 'center' ? (cols % 2 ? Math.floor(cols / 2) : cols / 2) : centerInfo.index, seatAlignment() === 'center' ? j : offset + j);
      }
    }

    // Piano — center straddles the midpoint of person columns
    data.push([]);
    var pianoPos = $('piano').value;
    var centerXlCol = 2 + maxCols - 1;
    var pianoXlCol = centerXlCol;
    if (pianoPos === 'stage-left') pianoXlCol = 2;
    else if (pianoPos === 'stage-right') pianoXlCol = 2 + (maxCols - 1) * 2;
    if (pianoPos !== 'none') {
      var pianoRow = new Array(totalXlCols).fill('');
      pianoRow[pianoXlCol] = 'Piano';
      data.push(pianoRow);
      var pianoExcelRow = data.length - 1;
      merges.push({ s: { r: pianoExcelRow, c: pianoXlCol }, e: { r: pianoExcelRow, c: pianoXlCol + 1 } });
      var pSt = {
        fill: { fgColor: { rgb: 'CCCCFF' } },
        font: { name: xlFont, bold: true, sz: 9 },
        alignment: { horizontal: 'center', vertical: 'center' },
        border: xlBorder()
      };
      styles[XLSX.utils.encode_cell({ r: pianoExcelRow, c: pianoXlCol })] = pSt;
      styles[XLSX.utils.encode_cell({ r: pianoExcelRow, c: pianoXlCol + 1 })] = JSON.parse(JSON.stringify(pSt));
    }

    // Conductor
    if ($('conductor').checked) {
      var condRow = new Array(totalXlCols).fill('');
      condRow[centerXlCol] = '指揮者';
      data.push(condRow);
      var condExcelRow = data.length - 1;
      merges.push({ s: { r: condExcelRow, c: centerXlCol }, e: { r: condExcelRow, c: centerXlCol + 1 } });
    }

    // Audience
    var audRow = new Array(totalXlCols).fill('');
    audRow[centerXlCol] = '↓ 客席 ↓';
    data.push(audRow);
    merges.push({ s: { r: data.length - 1, c: centerXlCol }, e: { r: data.length - 1, c: centerXlCol + 1 } });

    // Legend. 曲別声部を反映している場合は、従来の所属パート凡例は出さず、
    // 声部色と、この曲で使う所属パート模様だけを表示。
    if (showLegend) {
      if (!voiceLegendMode) {
        data.push([]);
        var legendRow = new Array(totalXlCols).fill('');
        legendRow[0] = '凡例:';
        for (var p = 0; p < parts.length; p++) legendRow[2 + p * 2] = parts[p].id + ' (' + parts[p].name + ')';
        data.push(legendRow);
        var lRow = data.length - 1;
        merges.push({ s: { r: lRow, c: 0 }, e: { r: lRow, c: 1 } });
        for (var p2 = 0; p2 < parts.length; p2++) {
          var lCol = 2 + p2 * 2;
          merges.push({ s: { r: lRow, c: lCol }, e: { r: lRow, c: lCol + 1 } });
          var xlLegendPattern = appPatternToExcel(parts[p2].pattern);
          var legendStyle = { alignment: { horizontal: 'center', vertical: 'center' }, border: xlBorder() };
          if (xlLegendPattern === 'solid') legendStyle.fill = { fgColor: { rgb: parts[p2].color.replace('#', '').toUpperCase() } };
          else legendStyle.fill = { patternType: xlLegendPattern, fgColor: { rgb: parts[p2].color.replace('#', '').toUpperCase() } };
          styles[XLSX.utils.encode_cell({ r: lRow, c: lCol })] = legendStyle;
          styles[XLSX.utils.encode_cell({ r: lRow, c: lCol + 1 })] = JSON.parse(JSON.stringify(legendStyle));
        }
      } else {
        data.push([]);
        var vlRowData = new Array(totalXlCols).fill('');
        vlRowData[0] = '声部色:';
        data.push(vlRowData);
        var vlRow = data.length - 1;
        merges.push({s:{r:vlRow,c:0},e:{r:vlRow,c:1}});
        for (var vi=0; vi<activeSongForLegend.voiceCount; vi++) {
          var vlCol=2+vi*2;
          if (vlCol >= totalXlCols) break;
          merges.push({s:{r:vlRow,c:vlCol},e:{r:vlRow,c:vlCol+1}});
          var vst={alignment:{horizontal:'center',vertical:'center'},border:xlBorder(),fill:{patternType:'solid',fgColor:{rgb:voiceColor(vi).replace('#','').toUpperCase()}},font:{name:xlFont,sz:9}};
          vlRowData[vlCol]=activeSongForLegend.voiceNames[vi]||voiceCircle(vi+1);
          styles[XLSX.utils.encode_cell({r:vlRow,c:vlCol})]=vst;
          styles[XLSX.utils.encode_cell({r:vlRow,c:vlCol+1})]=JSON.parse(JSON.stringify(vst));
        }

        // 所属パートが「塗りつぶし」の場合は、声部色だけで判別できるため凡例には出さない。
        var patternedBaseParts = [];
        for(var bp=0;bp<parts.length;bp++){
          var pid=parts[bp].id;
          var pat=(activeSongForLegend.partPatterns&&activeSongForLegend.partPatterns[pid])||parts[bp].pattern||'solid';
          if(pat !== 'solid') patternedBaseParts.push({part:parts[bp], pattern:pat});
        }
        if (patternedBaseParts.length) {
          data.push([]);
          var plRowData = new Array(totalXlCols).fill('');
          plRowData[0] = '所属パート模様:';
          data.push(plRowData);
          var plRow = data.length - 1;
          merges.push({s:{r:plRow,c:0},e:{r:plRow,c:1}});
          for(var bpi=0;bpi<patternedBaseParts.length;bpi++){
            var item=patternedBaseParts[bpi], pc=2+bpi*2;
            if(pc>=totalXlCols) break;
            merges.push({s:{r:plRow,c:pc},e:{r:plRow,c:pc+1}});
            var xp=appPatternToExcel(item.pattern);
            var pst={alignment:{horizontal:'center',vertical:'center'},border:xlBorder(),fill:{patternType:xp,fgColor:{rgb:'D9D9D9'},bgColor:{rgb:'FFFFFF'}},font:{name:xlFont,sz:9,bold:true}};
            plRowData[pc]=item.part.id;
            styles[XLSX.utils.encode_cell({r:plRow,c:pc})]=pst;
            styles[XLSX.utils.encode_cell({r:plRow,c:pc+1})]=JSON.parse(JSON.stringify(pst));
          }
        }
      }
    }

    var ws = XLSX.utils.aoa_to_sheet(data);
    for (var ref in styles) {
      if (!ws[ref]) ws[ref] = { t: 's', v: '' };
      ws[ref].s = styles[ref];
    }
    ws['!merges'] = merges;
    ws['!cols'] = [];
    for (var c = 0; c < totalXlCols; c++) ws['!cols'].push({ wch: 4 });
    ws['!rows'] = [];
    for (var r = 0; r < data.length; r++) ws['!rows'].push({ hpt: 26 });
    return ws;
  }

  function xlBorder() {
    return {
      top: { style: 'thin' }, bottom: { style: 'thin' },
      left: { style: 'thin' }, right: { style: 'thin' }
    };
  }

  var exportMode = false;

  function clearSelectionForExport() {
    selectedCells = [];
    activeSwatch = '';
    exportMode = true;
    renderStage();
  }

  function restoreAfterExport() {
    exportMode = false;
    renderStage();
  }

  function handleExportPdf() {
    if (grid.length === 0) { toast('先にレイアウトを作成してください'); return; }
    clearSelectionForExport();
    addExportHeader();
    toast('PDF生成中…');
    html2canvas($('stageCanvas'), { scale: 2, useCORS: true, backgroundColor: '#ffffff' }).then(function (canvas) {
      var jsPDF = window.jspdf.jsPDF;
      var imgW = canvas.width;
      var imgH = canvas.height;
      var orientation = imgW > imgH ? 'landscape' : 'portrait';
      var pdf = new jsPDF({ orientation: orientation, unit: 'px', format: [imgW / 2, imgH / 2] });
      pdf.addImage(canvas.toDataURL('image/png'), 'PNG', 0, 0, imgW / 2, imgH / 2);
      pdf.save(exportFileName($('patternName').value, 'pdf'));
      removeExportHeader();
      restoreAfterExport();
      toast('PDF出力完了');
    });
  }

  function handleExportPng() {
    if (grid.length === 0) { toast('先にレイアウトを作成してください'); return; }
    clearSelectionForExport();
    addExportHeader();
    toast('画像生成中…');
    html2canvas($('stageCanvas'), { scale: 2, useCORS: true, backgroundColor: '#ffffff' }).then(function (canvas) {
      var link = document.createElement('a');
      link.download = exportFileName($('patternName').value, 'png');
      link.href = canvas.toDataURL('image/png');
      link.click();
      removeExportHeader();
      restoreAfterExport();
      toast('画像出力完了');
    });
  }

  function addExportHeader() {
    var header = document.createElement('div');
    header.id = 'exportHeader';
    header.style.cssText = 'padding:8px 0 12px;font:bold 16px "HG丸ｺﾞｼｯｸM-PRO","Zen Kaku Gothic New",sans-serif;color:#20252a;';
    var title = $('patternName').value || 'ステージシート';
    var dateStr = todayStr().replace(/(\d{4})(\d{2})(\d{2})/, '$1/$2/$3');
    header.textContent = title + '  ' + dateStr;
    $('stageCanvas').insertBefore(header, $('stageCanvas').firstChild);
  }

  function removeExportHeader() {
    var h = document.getElementById('exportHeader');
    if (h) h.remove();
  }

  /* ═══════════ Pattern Management ═══════════ */
  function handleSavePattern() {
    if (window.StageCloud) window.StageCloud.saveFromToolbar();
    else handleExportProject();
  }

  function buildProjectData() {
    return {
      version: 3,
      columnCounts: Array.from(document.querySelectorAll(".col-count"), function(i){return i.value;}),
      name: $('patternName').value,
      grid: JSON.parse(JSON.stringify(grid)),
      parts: JSON.parse(JSON.stringify(parts)),
      autoPartOrder: JSON.parse(JSON.stringify(autoPartOrder)),
      members: JSON.parse(JSON.stringify(members)),
      patterns: JSON.parse(JSON.stringify(patterns)),
      currentPattern: currentPattern,
      columnCount: $('columnCount').value,
      flatFirst: $('flatFirst').checked,
      piano: $('piano').value,
      conductor: $('conductor').checked,
      centerMark: $('centerMark').checked,
      seatAlignment: seatAlignment(),
      songVoiceData: JSON.parse(JSON.stringify(songVoiceData))
    };
  }

  function handleExportProject() {
    var data = buildProjectData();
    var json = JSON.stringify(data, null, 2);
    var blob = new Blob([json], { type: 'application/json' });
    var link = document.createElement('a');
    link.download = exportFileName($('patternName').value || 'StageSheet', 'json');
    link.href = URL.createObjectURL(blob);
    link.click();
    URL.revokeObjectURL(link.href);
    toast('プロジェクトをファイルに保存しました');
  }

  // JSON復元では、保存時の「色とパート」状態をそのまま尊重する。
  // S/A/T/Bは新規作成時の初期値にすぎず、利用者が削除して保存したパートを
  // JSON読込時に自動復活させない。旧JSONでparts自体が無い場合のみ初期SATBを使う。
  function restoreSavedParts(partList) {
    return Array.isArray(partList) ? JSON.parse(JSON.stringify(partList)) : JSON.parse(JSON.stringify(DEFAULT_PARTS));
  }

  function restoreSavedMembers(memberMap) {
    return memberMap && typeof memberMap === 'object' ? JSON.parse(JSON.stringify(memberMap)) : {};
  }

  // V55以降はdisplay/memberIdもJSONに保存される。復元時にdisplayを再計算すると、
  // 削除済みパートの有無によって「山田花→山田」のように表示名が変わり、
  // セルの保存名と選択肢が一致しなくなるため、保存済みdisplayを優先する。
  // 古いJSONなどdisplayが無いメンバーがいる場合だけ再計算する。
  function prepareImportedMemberDisplays(memberMap) {
    ensureMemberIdentities(memberMap);
    var all = Object.keys(memberMap || {}).reduce(function(acc, pid){ return acc.concat(memberMap[pid] || []); }, []);
    var needsDisplay = all.some(function(m){ return !String(m.display || '').trim(); });
    if (needsDisplay) {
      var savedMembers = members;
      members = memberMap;
      computeDisplayNames();
      members = savedMembers;
    }
  }

  function restoreProjectData(data, exact) {
        if (!data || !Array.isArray(data.grid) || !Array.isArray(data.patterns || [])) throw Error('STAGEのJSON形式ではありません');
        function validGrid(g){return Array.isArray(g)&&g.length<=100&&g.every(function(r){return Array.isArray(r)&&r.length<=200&&r.every(function(c){return c&&typeof c==='object'&&(!c.part||typeof c.part==='string')&&(!c.name||typeof c.name==='string');});});}
        function validMembers(m){return m==null||(typeof m==='object'&&!Array.isArray(m)&&Object.keys(m).every(function(k){return !['__proto__','constructor','prototype'].includes(k)&&Array.isArray(m[k])&&m[k].every(function(x){return x&&typeof x==='object';});}));}
        function validParts(p){return p==null||(Array.isArray(p)&&p.every(function(x){return x&&typeof x.id==='string'&&!['__proto__','constructor','prototype'].includes(x.id); }));}
        if (!validGrid(data.grid)||!validMembers(data.members)||!validParts(data.parts)||(data.patterns||[]).some(function(p){return !p||!validGrid(p.grid)||!validMembers(p.members)||!validParts(p.parts);})) throw Error('配置データの形式を確認してください');
        webRestoreEpoch++;
        grid = JSON.parse(JSON.stringify(data.grid));
        selectedCells = []; activeSwatch = ''; cellMode = 'select'; undoHistory = []; updateUndoButton(); deletedPartHistory = []; pendingMemberFile = null; editingPartId = null; patternNameDirty = false;
        parts = restoreSavedParts(data.parts);
        autoPartOrder = Array.isArray(data.autoPartOrder) ? JSON.parse(JSON.stringify(data.autoPartOrder)) : parts.map(function (x) { return x.id; });
        normalizeAutoPartOrder();
        members = restoreSavedMembers(data.members);
        if (data.patterns) {
          patterns = data.patterns.map(function (p) {
            var copy = JSON.parse(JSON.stringify(p));
            copy.parts = restoreSavedParts(Array.isArray(copy.parts) ? copy.parts : data.parts);
            copy.autoPartOrder = Array.isArray(copy.autoPartOrder) ? JSON.parse(JSON.stringify(copy.autoPartOrder)) : (Array.isArray(data.autoPartOrder) ? JSON.parse(JSON.stringify(data.autoPartOrder)) : copy.parts.map(function (x) { return x.id; }));
            copy.members = restoreSavedMembers(copy.members || data.members || {});
            prepareImportedMemberDisplays(copy.members);
            copy.songVoiceData = normalizeSongVoiceData(copy.songVoiceData);
            return copy;
          });
        } else {
          patterns = [];
        }
        currentPattern = Number.isInteger(data.currentPattern) && data.currentPattern >= 0 && patterns[data.currentPattern] ? data.currentPattern : -1;
        // 保存済みパターンを表示している場合は、そのパターン専用のメンバー表を優先。
        // 旧形式JSONで members がパターン内にない場合は、トップレベルの members を使用。
        songVoiceData = normalizeSongVoiceData(data.songVoiceData);
        if (!exact && currentPattern >= 0 && patterns[currentPattern]) {
          if (Array.isArray(patterns[currentPattern].parts)) parts = restoreSavedParts(patterns[currentPattern].parts);
          autoPartOrder = Array.isArray(patterns[currentPattern].autoPartOrder) ? JSON.parse(JSON.stringify(patterns[currentPattern].autoPartOrder)) : parts.map(function (x) { return x.id; });
          normalizeAutoPartOrder();
          if (patterns[currentPattern].members) members = restoreSavedMembers(patterns[currentPattern].members);
          songVoiceData = normalizeSongVoiceData(patterns[currentPattern].songVoiceData);
        }
        $('patternName').value = data.name || '配置パターン 1';
        $('columnCount').value = Math.min(20,Math.max(1,parseInt(data.columnCount)||5));
        $('flatFirst').checked = !!data.flatFirst;
        $('piano').value = data.piano || 'center';
        $('conductor').checked = data.conductor !== false;
        $('centerMark').checked = !!data.centerMark;
        $('seatAlignment').value = data.seatAlignment || (currentPattern >= 0 && patterns[currentPattern] && patterns[currentPattern].seatAlignment) || 'left';
        rebuildPartSelect();
        renderColumnInputs();
        renderPalette();
        renderAutoPartOrder();
        prepareImportedMemberDisplays(members);
        updateMemberCounts();
        // 読み込んだ総人数と縦列数から、各列に必要な人数を自動計算
        renderColumnInputs();
        if (Array.isArray(data.columnCounts)) {
          document.querySelectorAll('.col-count').forEach(function(inp,i){ if (data.columnCounts[i] != null) inp.value = data.columnCounts[i]; });
        } else if (grid.length) {
          document.querySelectorAll('.col-count').forEach(function(inp,i){ if(grid[i]) inp.value=grid[i].length; });
        } else {
          autoBalanceColumnCounts();
        }
        renderPatternTabs();
        renderStage();
        var total = Object.values(members).flat().length;
        $('memberStatus').textContent = total ? '復元済み (' + total + '名)' : '未読み込み';
        $('fileName').textContent = total ? '復元された名簿' : 'メンバー.xlsx / メンバー.csv';
        $('memberLoadProtectModal').style.display = 'none';
        $('memberBuilderModal').style.display = 'none';
        $('songVoiceModal').style.display = 'none';
        $('xlsxModal').style.display = 'none';
        mbAttendance=[]; mbMaster=[]; mbMerged=[]; mbManual=[]; mbExcluded=[]; mbParts=['S','A','T','B']; mbSheetOrder=[]; ['memberFile','importProject','mbCsvFile','mbMasterFile'].forEach(function(id){if($(id))$(id).value='';}); $('songVoiceModalBody').textContent=''; mbRender();
  }

  function handleImportProject(e) {
    var file = e.target.files[0];
    if (!file) return;
    if (window.StageCloud && !window.StageCloud.canEdit()) { e.target.value=''; return; }
    var reader = new FileReader(), epoch = webRestoreEpoch;
    reader.onload = function (evt) {
      if(!webMayApply(epoch))return;
      try {
        var data=JSON.parse(evt.target.result);
        restoreProjectData(data,Array.isArray(data.columnCounts));
        toast('プロジェクトを復元しました');
      } catch (err) {
        toast('読み込みエラー: ' + err.message);
      }
    };
    reader.readAsText(file);
    e.target.value = '';
  }

  function handleClearPattern() {
    if (grid.length) pushUndo('クリア');
    grid = [];
    selectedCells = [];
    activeSwatch = '';
    renderPalette();
    renderStage();
    toast('クリアしました');
  }

  function handleResetAll() {
    if (!confirm('すべてのデータ（メンバー・パート・全パターン）をクリアしてよろしいですか？')) return;
    grid = [];
    selectedCells = [];
    activeSwatch = '';
    editingPartId = null;
    members = {};
    undoHistory = [];
    parts = JSON.parse(JSON.stringify(DEFAULT_PARTS));
    autoPartOrder = DEFAULT_PARTS.map(function (p) { return p.id; });
    patterns = [];
    songVoiceData = { songs: [], activeSongId: null, showOnStage: false };
    currentPattern = 0;
    $('patternName').value = '配置パターン 1';
    $('columnCount').value = '5';
    $('flatFirst').checked = false;
    $('piano').value = 'center';
    $('conductor').checked = true;
    $('memberStatus').textContent = '未読み込み';
    $('fileName').textContent = 'メンバー.xlsx / メンバー.csv';
    // Web版では個人情報を端末のlocalStorageに保存しない。
    rebuildPartSelect();
    renderColumnInputs();
    renderPalette();
    updateMemberCounts();
    renderPatternTabs();
    renderStage();
    toast('すべてクリアしました');
  }

  function saveCurrentPatternState() {
    if (currentPattern >= 0 && patterns[currentPattern]) {
      patterns[currentPattern].name = $('patternName').value || patterns[currentPattern].name;
      patterns[currentPattern].grid = JSON.parse(JSON.stringify(grid));
      patterns[currentPattern].parts = JSON.parse(JSON.stringify(parts));
      patterns[currentPattern].autoPartOrder = JSON.parse(JSON.stringify(autoPartOrder));
      patterns[currentPattern].members = JSON.parse(JSON.stringify(members));
      patterns[currentPattern].songVoiceData = JSON.parse(JSON.stringify(songVoiceData));
      patterns[currentPattern].seatAlignment = seatAlignment();
      patternNameDirty = false;
    }
  }

  function detachWorkingPattern(name) {
    patternNameDirty = false;
    // 保存済みパターンとの紐付けだけを外す。
    // ここでは保存しないことが重要。新規シートの空グリッドを
    // 直前の保存済みパターンへ上書きしてしまう事故を防ぐ。
    currentPattern = -1;
    selectedCells = [];
    activeSwatch = '';
    songVoiceData = { songs: [], activeSongId: null, showOnStage: false };
    $('patternName').value = name;
    renderPatternTabs();
    rebuildPartSelect();
    renderPalette();
    renderAutoPartOrder();
    updateMemberCounts();
    renderStage();
  }

  function handleNewPattern() {
    // 保存済みパターンを表示中なら、その内容は既に保存先を持っているので
    // 新規シート作成時に確認は不要。必要なら現在の編集内容を保存してから切り離す。
    if (grid.length > 0 && currentPattern >= 0 && patterns[currentPattern]) {
      saveCurrentPatternState();
    }

    // 「この配置を追加」されていない編集中シートを破棄する場合は確認する。
    // 新規シート／流用シート／追加後の独立した編集中シートはいずれも
    // currentPattern === -1 なので、ここでユーザーに明示的に確認する。
    if (grid.length > 0 && currentPattern < 0) {
      var ok = confirm('現在作成中のシートはまだ追加されていません。\nこのシートを破棄して、新しいまっさらなシートを作成しますか？');
      if (!ok) return;
    }

    var inputs = $('columnInputs').querySelectorAll('.col-count');
    if (inputs.length === 0) { toast('先に会場レイアウトを設定してください'); return; }

    grid = [];
    for (var i = 0; i < inputs.length; i++) {
      var count = parseInt(inputs[i].value) || 8;
      var row = [];
      for (var j = 0; j < count; j++) row.push({ part: '', name: '' });
      grid.push(row);
    }

    // ここで先に保存済みパターンとの紐付けを切る。
    // 以降の描画処理が空グリッドを保存済みパターンへ書き戻すことはない。
    detachWorkingPattern('配置パターン ' + (patterns.length + 1));
    toast('新規シートを作成しました（保存済みパターンは変更されません）');
  }

  function handleReusePattern() {
    if (grid.length === 0) { toast('流用する配置がありません'); return; }

    var sourceName = $('patternName').value || '配置パターン';
    var copiedGrid = JSON.parse(JSON.stringify(grid));
    var copiedParts = JSON.parse(JSON.stringify(parts));
    var copiedAutoPartOrder = JSON.parse(JSON.stringify(autoPartOrder));
    var copiedMembers = JSON.parse(JSON.stringify(members));
    var copiedSongVoiceData = JSON.parse(JSON.stringify(songVoiceData));
    var copiedSeatAlignment = seatAlignment();

    // 現在のシートがまだ「この配置を追加」されていない編集中シートなら、
    // 流用元をその時点の状態で保存済みパターンに追加してから流用する。
    // これにより「流用したあと元の配置が消える」ことを防ぐ。
    // 現在のシートが保存済みパターンに紐づいていない、または
    // currentPattern が無効（初回起動時など）なら、流用元をこの時点で保存する。
    // 以前は currentPattern が 0 のまま patterns が空だと、この条件に入らず、
    // 1回目のクリックでは保存されず、2回目で保存される不具合があった。
    if (currentPattern < 0 || !patterns[currentPattern]) {
      patterns.push({
        name: sourceName,
        grid: JSON.parse(JSON.stringify(grid)),
        parts: JSON.parse(JSON.stringify(parts)),
        autoPartOrder: JSON.parse(JSON.stringify(autoPartOrder)),
        members: JSON.parse(JSON.stringify(members)),
        seatAlignment: seatAlignment(),
      songVoiceData: JSON.parse(JSON.stringify(songVoiceData))
      });
      renderPatternTabs();
    } else {
      saveCurrentPatternState();
    }

    // 保存した流用元とは別の、独立した編集中シートとしてコピーを作る。
    grid = copiedGrid;
    parts = copiedParts;
    autoPartOrder = copiedAutoPartOrder;
    normalizeAutoPartOrder();
    members = copiedMembers;
    songVoiceData = copiedSongVoiceData;
    $('seatAlignment').value = copiedSeatAlignment;
    currentPattern = -1;
    selectedCells = [];
    activeSwatch = '';
    $('patternName').value = sourceName + ' の流用';
    rebuildPartSelect();
    renderPalette();
    renderAutoPartOrder();
    updateMemberCounts();
    renderStage();
    renderPatternTabs();
    toast('流用元を保存し、現在の配置を新しいシートとして流用しました');
  }

  function handleOverwritePattern() {
    if (currentPattern < 0 || !patterns[currentPattern]) {
      toast('上書き保存する追加済み配置をタブから選択してください');
      return;
    }
    patterns[currentPattern].name = $('patternName').value || patterns[currentPattern].name;
    patterns[currentPattern].grid = JSON.parse(JSON.stringify(grid));
    patterns[currentPattern].parts = JSON.parse(JSON.stringify(parts));
    patterns[currentPattern].autoPartOrder = JSON.parse(JSON.stringify(autoPartOrder));
    patterns[currentPattern].members = JSON.parse(JSON.stringify(members));
    patterns[currentPattern].songVoiceData = JSON.parse(JSON.stringify(songVoiceData));
    patterns[currentPattern].seatAlignment = seatAlignment();
    patternNameDirty = false;
    renderPatternTabs();
    updateMemberCounts();
    // v67 fix: 上書き保存した瞬間に「保存済み」へ更新する。
    updateSaveStateBadge();
    toast('「' + patterns[currentPattern].name + '」を上書き保存しました');
  }

  function handleAddPattern() {
    if (grid.length === 0) { toast('先にレイアウトを作成してください'); return; }
    saveCurrentPatternState();
    patterns.push({
      name: $('patternName').value || ('パターン ' + (patterns.length + 1)),
      grid: JSON.parse(JSON.stringify(grid)),
      parts: JSON.parse(JSON.stringify(parts)),
      autoPartOrder: JSON.parse(JSON.stringify(autoPartOrder)),
      members: JSON.parse(JSON.stringify(members)),
      seatAlignment: seatAlignment(),
      songVoiceData: JSON.parse(JSON.stringify(songVoiceData))
    });
    // 追加直後は、追加したパターンを「現在選択中の保存済みパターン」として扱う。
    // これにより、追加直後に「新規シート」を押しても
    // 「このシートはまだ追加されていません」という確認が出ない。
    // その後の編集を保存済みパターンへ反映する場合は、これまでどおり「上書き保存」を使う。
    currentPattern = patterns.length - 1;
    patternNameDirty = false;
    selectedCells = [];
    renderPatternTabs();
    renderStage();
    // v67 fix: 追加直後の表示状態を保存済みスナップショットとして確定し、
    // 保存状態バッジもその場で再評価する。タブの選び直しを不要にする。
    saveCurrentPatternState();
    updateSaveStateBadge();
    toast('配置パターンを追加しました');
  }

  function deletePattern(idx) {
    if (!patterns[idx]) return;
    var name = patterns[idx].name || ('パターン ' + (idx + 1));
    if (!confirm('「' + name + '」を削除しますか？\n削除した配置はタブから外れ、全パターン出力の対象外になります。')) return;

    var wasCurrent = (idx === currentPattern);
    patterns.splice(idx, 1);

    if (wasCurrent) {
      // 現在表示中の配置は消さず、保存済みタブとの紐付けだけ外す。
      // そのまま編集中シートとして残すので、削除しても内容を失わない。
      currentPattern = -1;
      $('patternName').value = name + '（編集中）';
      selectedCells = [];
      rebuildPartSelect();
      renderPalette();
      updateMemberCounts();
      renderStage();
    } else if (currentPattern > idx) {
      currentPattern--;
    }
    renderPatternTabs();
    toast('配置パターン「' + name + '」を削除しました');
  }

  function renderPatternTabs() {
    var tabs = $('patternTabs');
    tabs.innerHTML = '';
    for (var i = 0; i < patterns.length; i++) {
      var tab = document.createElement('div');
      tab.className = 'pattern-tab' + (i === currentPattern ? ' active' : '');
      tab.dataset.idx = i;
      tab.title = 'クリックで配置を表示、ダブルクリックでシート名を変更します。';

      var label = document.createElement('span');
      label.className = 'pattern-tab-label';
      label.textContent = patterns[i].name;
      tab.appendChild(label);

      var deleteBtn = document.createElement('button');
      deleteBtn.type = 'button';
      deleteBtn.className = 'pattern-tab-delete';
      deleteBtn.textContent = '×';
      deleteBtn.title = 'この配置をタブから削除し、全パターン出力の対象から外します。';
      deleteBtn.setAttribute('aria-label', patterns[i].name + 'を削除');
      deleteBtn.addEventListener('click', function (e) {
        e.preventDefault();
        e.stopPropagation();
        deletePattern(parseInt(this.parentNode.dataset.idx));
      });
      tab.appendChild(deleteBtn);

      tab._clickTimer = null;
      tab.addEventListener('click', function (e) {
        if (e.target.classList.contains('pattern-tab-delete') || e.target.classList.contains('pattern-tab-edit')) return;
        var btn = this;
        if (btn._clickTimer) return;
        btn._clickTimer = setTimeout(function () {
          btn._clickTimer = null;
          switchPattern(parseInt(btn.dataset.idx));
        }, 250);
      });
      tab.addEventListener('dblclick', function (e) {
        if (e.target.classList.contains('pattern-tab-delete')) return;
        e.stopPropagation();
        var btn = this;
        if (btn._clickTimer) { clearTimeout(btn._clickTimer); btn._clickTimer = null; }
        var idx = parseInt(btn.dataset.idx);
        var input = document.createElement('input');
        input.type = 'text';
        input.className = 'pattern-tab-edit';
        input.value = patterns[idx].name;
        label.textContent = '';
        label.appendChild(input);
        input.focus();
        input.select();
        var commit = function () {
          var val = input.value.trim() || patterns[idx].name;
          patterns[idx].name = val;
          if (idx === currentPattern) $('patternName').value = val;
          renderPatternTabs();
        };
        input.addEventListener('blur', commit);
        input.addEventListener('keydown', function (ke) {
          if (ke.key === 'Enter') { ke.preventDefault(); input.blur(); }
          if (ke.key === 'Escape') { input.value = patterns[idx].name; input.blur(); }
        });
      });
      tabs.appendChild(tab);
    }
  }

  function switchPattern(idx) {
    if (patterns[currentPattern]) {
      patterns[currentPattern].grid = JSON.parse(JSON.stringify(grid));
      patterns[currentPattern].parts = JSON.parse(JSON.stringify(parts));
      patterns[currentPattern].autoPartOrder = JSON.parse(JSON.stringify(autoPartOrder));
      patterns[currentPattern].members = JSON.parse(JSON.stringify(members));
      patterns[currentPattern].songVoiceData = JSON.parse(JSON.stringify(songVoiceData));
      patterns[currentPattern].seatAlignment = seatAlignment();
    }
    currentPattern = idx;
    patternNameDirty = false;
    var p = patterns[idx];
    grid = JSON.parse(JSON.stringify(p.grid));
    // 保存済みパターンを切り替えるときは、そのパターンで保存した
    // 「色とパート」の状態をそのまま復元する。
    // JSON全体の復元時とは違い、ここでは削除したS/A/T/Bを勝手に
    // 再構成しない。例えば女声パターンでT/Bを削除した状態は、
    // 混声パターンへ移動しても女声パターン側では削除状態を維持する。
    if (Array.isArray(p.parts)) parts = JSON.parse(JSON.stringify(p.parts));
    else parts = JSON.parse(JSON.stringify(parts));
    autoPartOrder = Array.isArray(p.autoPartOrder) ? JSON.parse(JSON.stringify(p.autoPartOrder)) : parts.map(function (x) { return x.id; });
    normalizeAutoPartOrder();
    // 各配置パターン専用のメンバー表を復元。
    // パターン切替では、そのパターンで実際に読み込んだメンバー構成を
    // そのまま戻す。別パターンで読み込んだ混声メンバー表を混ぜない。
    if (p.members) { members = JSON.parse(JSON.stringify(p.members)); ensureMemberIdentities(members); computeDisplayNames(); }
    songVoiceData = normalizeSongVoiceData(p.songVoiceData);
    $('seatAlignment').value = p.seatAlignment || 'left';
    $('patternName').value = p.name;
    selectedCells = [];
    rebuildPartSelect();
    renderPalette();
    renderAutoPartOrder();
    updateMemberCounts();
    computeDisplayNames();
    var total = Object.values(members).flat().length;
    $('memberStatus').textContent = total > 0 ? '配置専用メンバー (' + total + '名)' : '未読み込み';
    renderStage();
    renderPatternTabs();
  }

  function handleExportAll() {
    // 「全パターン」は、下にタブ表示されている「この配置を追加」済みの
    // 保存済みパターンだけを出力する。現在編集中のシートは含めない。
    if (patterns.length === 0) {
      toast('追加済みのパターンがありません');
      return;
    }
    // 現在表示中の保存済みタブを編集していた場合、出力前に最新状態を反映する。
    saveCurrentPatternState();
    var allPatterns = patterns.slice();
    var issues = [];
    allPatterns.forEach(function (pat) {
      var result = getPlacementCheck(pat.grid || [], pat.members || {});
      if (placementCheckHasIssues(result)) issues.push({ name: pat.name, result: result });
    });
    if (issues.length) {
      var detail = issues.map(function (x) {
        return '・' + x.name + '：未配置 ' + x.result.missing.reduce(function(a,y){return a+y.count;},0) + '名 / 重複 ' + x.result.duplicates.reduce(function(a,y){return a+y.count;},0) + '件 / 名前なし ' + x.result.emptyNameCells.length + 'セル';
      }).join('\n');
      if (!confirm('配置チェックで問題があるパターンがあります。\n\n' + detail + '\n\nこのまま全パターンをExcel出力しますか？')) return;
    }

    var savedGrid = grid;
    var savedParts = parts;
    var savedMembers = members;
    var savedSongVoiceData = songVoiceData;
    var savedSeatAlignment = seatAlignment();
    var wb = XLSX.utils.book_new();
    var usedNames = {};
    for (var p = 0; p < allPatterns.length; p++) {
      grid = allPatterns[p].grid;
      if (allPatterns[p].parts) parts = allPatterns[p].parts;
      if (allPatterns[p].members) { members = JSON.parse(JSON.stringify(allPatterns[p].members)); ensureMemberIdentities(members); computeDisplayNames(); }
      songVoiceData = normalizeSongVoiceData(allPatterns[p].songVoiceData);
      $('seatAlignment').value = allPatterns[p].seatAlignment || 'left';
      var ws = buildExcelSheet(allPatterns[p].name, true);
      var baseName = (allPatterns[p].name || ('パターン' + (p + 1))).substring(0, 31);
      var sheetName = baseName;
      if (usedNames[sheetName]) {
        var n = 2;
        while (usedNames[baseName.substring(0, 28) + '(' + n + ')']) n++;
        sheetName = baseName.substring(0, 28) + '(' + n + ')';
      }
      usedNames[sheetName] = true;
      XLSX.utils.book_append_sheet(wb, ws, sheetName);
    }
    grid = savedGrid;
    parts = savedParts;
    members = savedMembers;
    songVoiceData = savedSongVoiceData;
    $('seatAlignment').value = savedSeatAlignment;
    XLSX.writeFile(wb, exportFileName('全パターン', 'xlsx'));
    toast('全パターンExcel出力完了');
  }

  function handleExportAllOneSheet() {
    // こちらも下にタブ表示されている保存済みパターンだけを出力する。
    if (patterns.length === 0) {
      toast('追加済みのパターンがありません');
      return;
    }
    // 現在表示中の保存済みタブを編集していた場合、出力前に最新状態を反映する。
    saveCurrentPatternState();
    var allPatterns = patterns.slice();
    var issues = [];
    allPatterns.forEach(function (pat) {
      var result = getPlacementCheck(pat.grid || [], pat.members || {});
      if (placementCheckHasIssues(result)) issues.push({ name: pat.name, result: result });
    });
    if (issues.length) {
      var detail = issues.map(function (x) {
        return '・' + x.name + '：未配置 ' + x.result.missing.reduce(function(a,y){return a+y.count;},0) + '名 / 重複 ' + x.result.duplicates.reduce(function(a,y){return a+y.count;},0) + '件 / 名前なし ' + x.result.emptyNameCells.length + 'セル';
      }).join('\n');
      if (!confirm('配置チェックで問題があるパターンがあります。\n\n' + detail + '\n\nこのまま全パターンをExcel出力しますか？')) return;
    }

    var savedGrid = grid;
    var savedParts = parts;
    var savedMembers = members;
    var savedSongVoiceData = songVoiceData;
    var savedSeatAlignment = seatAlignment();
    var showLegend = true;
    var isFlat = $('flatFirst').checked;
    var xlFont = 'HG丸ｺﾞｼｯｸM-PRO';
    var dateStr = todayStr().replace(/(\d{4})(\d{2})(\d{2})/, '$1/$2/$3');
    var data = [];
    var styles = {};
    var merges = [];

    for (var pi = 0; pi < allPatterns.length; pi++) {
      var pat = allPatterns[pi];
      grid = pat.grid;
      if (pat.parts) parts = pat.parts;
      if (pat.members) { members = JSON.parse(JSON.stringify(pat.members)); ensureMemberIdentities(members); computeDisplayNames(); }
      songVoiceData = normalizeSongVoiceData(pat.songVoiceData);
      $('seatAlignment').value = pat.seatAlignment || 'left';
      var numRows = grid.length;
      var maxCols = 0;
      for (var r = 0; r < grid.length; r++) if (grid[r].length > maxCols) maxCols = grid[r].length;
      var activeSongForLegend = getActiveSong();
    var voiceLegendMode = !!(activeSongForLegend && activeSongForLegend.applyToStage);
    var totalXlCols = 2 + maxCols * 2;
    if (showLegend && voiceLegendMode) totalXlCols = Math.max(totalXlCols, 34);
      var centerInfo = (function () {
        if (!maxCols) return { mode: 'none', index: -1 };
        return maxCols % 2 === 0 ? { mode: 'line', index: maxCols / 2 } : { mode: 'person', index: Math.floor(maxCols / 2) };
      })();

      // Title row
      data.push([pat.name + '  ' + dateStr]);
      // Grid rows (back to front)
      for (var i = numRows - 1; i >= 0; i--) {
        var label = (i === 0 && isFlat) ? 'ベタ' : ((i + (isFlat ? 0 : 1)) + '段目');
        var cols = grid[i].length;
        var offset = (excelSeatStart(maxCols, cols) - 2) / 2;
        var rowData = new Array(totalXlCols).fill('');
        rowData[0] = label;
        for (var j = 0; j < cols; j++) {
          var cell = grid[i][j];
          rowData[excelSeatStart(maxCols, cols) + j * 2] = cell.name || cell.part || '';
        }
        data.push(rowData);

        var excelRow = data.length - 1;
        merges.push({ s: { r: excelRow, c: 0 }, e: { r: excelRow, c: 1 } });
        var labelSt = {
          fill: { fgColor: { rgb: '0070C0' } },
          font: { name: xlFont, color: { rgb: 'FFFFFF' }, bold: true, sz: 9 },
          alignment: { horizontal: 'center', vertical: 'center' },
          border: xlBorder()
        };
        styles[XLSX.utils.encode_cell({ r: excelRow, c: 0 })] = labelSt;
        styles[XLSX.utils.encode_cell({ r: excelRow, c: 1 })] = JSON.parse(JSON.stringify(labelSt));

        for (var j = 0; j < cols; j++) {
          var cell = grid[i][j];
          var xlCol = excelSeatStart(maxCols, cols) + j * 2;
          merges.push({ s: { r: excelRow, c: xlCol }, e: { r: excelRow, c: xlCol + 1 } });
          var st = {
            alignment: { horizontal: 'center', vertical: 'center' },
            border: xlBorder(),
            font: { name: xlFont, sz: 10 }
          };
          var partInfo = getPartInfo(cell.part);
          var vv = getVoiceVisualForCell(cell);
          if (vv) {
            var xlVoicePattern = appPatternToExcel(vv.pattern);
            st.fill = { patternType: xlVoicePattern === 'solid' ? 'solid' : xlVoicePattern, fgColor: { rgb: vv.color.replace('#','').toUpperCase() }, bgColor: { rgb: 'FFFFFF' } };
          } else if (partInfo) {
            var xlPat = appPatternToExcel(partInfo.pattern);
            if (xlPat === 'solid') {
              st.fill = { fgColor: { rgb: partInfo.color.replace('#', '').toUpperCase() } };
            } else {
              st.fill = {
                patternType: xlPat,
                fgColor: { rgb: partInfo.color.replace('#', '').toUpperCase() }
              };
            }
          }
          styles[XLSX.utils.encode_cell({ r: excelRow, c: xlCol })] = st;
          styles[XLSX.utils.encode_cell({ r: excelRow, c: xlCol + 1 })] = JSON.parse(JSON.stringify(st));
          applyCenterToMergedCellStyles(styles, excelRow, xlCol, seatAlignment() === 'center' ? (cols % 2 ? 'person' : 'line') : centerInfo.mode, seatAlignment() === 'center' ? (cols % 2 ? Math.floor(cols / 2) : cols / 2) : centerInfo.index, seatAlignment() === 'center' ? j : offset + j);
        }
      }
      // パターンごとの凡例。曲別声部を保存している場合は声部凡例を出す。
      if (showLegend) {
        var oneSheetSong = getActiveSong();
        var oneSheetVoiceMode = !!(oneSheetSong && oneSheetSong.applyToStage);
        data.push([]);
        var legendStartRow = data.length;
        var legendLabel = new Array(totalXlCols).fill('');
        legendLabel[0] = oneSheetVoiceMode ? '声部凡例:' : '凡例:';
        data.push(legendLabel);
        var lr = data.length - 1;
        merges.push({s:{r:lr,c:0},e:{r:lr,c:1}});
        if (oneSheetVoiceMode) {
          for (var lvi=0;lvi<oneSheetSong.voiceCount;lvi++) {
            var lc=2+lvi*2; if(lc>=totalXlCols) break;
            merges.push({s:{r:lr,c:lc},e:{r:lr,c:lc+1}});
            var lst={alignment:{horizontal:'center',vertical:'center'},border:xlBorder(),fill:{patternType:'solid',fgColor:{rgb:voiceColor(lvi).replace('#','').toUpperCase()}},font:{name:xlFont,sz:9}};
            legendLabel[lc]=oneSheetSong.voiceNames[lvi]||voiceCircle(lvi+1);
            styles[XLSX.utils.encode_cell({r:lr,c:lc})]=lst;
            styles[XLSX.utils.encode_cell({r:lr,c:lc+1})]=JSON.parse(JSON.stringify(lst));
          }
          // 「塗りつぶし」の所属パートは声部色だけで判別できるため、凡例には出さない。
          var patternedParts=[];
          for(var lpi=0;lpi<parts.length;lpi++){
            var lpid=parts[lpi].id;
            var lpat=(oneSheetSong.partPatterns&&oneSheetSong.partPatterns[lpid])||parts[lpi].pattern||'solid';
            if(lpat!=='solid') patternedParts.push({part:parts[lpi],pattern:lpat});
          }
          if(patternedParts.length){
            var prData=new Array(totalXlCols).fill(''); prData[0]='所属パート模様:'; data.push(prData); var pr=data.length-1;
            merges.push({s:{r:pr,c:0},e:{r:pr,c:1}});
            for(var lpi2=0;lpi2<patternedParts.length;lpi2++){
              var pitem=patternedParts[lpi2], lpc=2+lpi2*2; if(lpc>=totalXlCols) break;
              merges.push({s:{r:pr,c:lpc},e:{r:pr,c:lpc+1}});
              var lxp=appPatternToExcel(pitem.pattern);
              var lpst={alignment:{horizontal:'center',vertical:'center'},border:xlBorder(),fill:{patternType:lxp,fgColor:{rgb:'D9D9D9'},bgColor:{rgb:'FFFFFF'}},font:{name:xlFont,sz:9,bold:true}};
              prData[lpc]=pitem.part.id; styles[XLSX.utils.encode_cell({r:pr,c:lpc})]=lpst; styles[XLSX.utils.encode_cell({r:pr,c:lpc+1})]=JSON.parse(JSON.stringify(lpst));
            }
          }
        } else {
          for(var lpi2=0;lpi2<parts.length;lpi2++){
            var lc2=2+lpi2*2; if(lc2>=totalXlCols) break;
            merges.push({s:{r:lr,c:lc2},e:{r:lr,c:lc2+1}});
            var lp2=appPatternToExcel(parts[lpi2].pattern);
            var ls2={alignment:{horizontal:'center',vertical:'center'},border:xlBorder(),fill:{patternType:lp2,fgColor:{rgb:parts[lpi2].color.replace('#','').toUpperCase()}},font:{name:xlFont,sz:9}};
            legendLabel[lc2]=parts[lpi2].id+' ('+parts[lpi2].name+')'; styles[XLSX.utils.encode_cell({r:lr,c:lc2})]=ls2; styles[XLSX.utils.encode_cell({r:lr,c:lc2+1})]=JSON.parse(JSON.stringify(ls2));
          }
        }
      }
      // Blank separator between patterns
      data.push([]);
    }

    grid = savedGrid;
    parts = savedParts;
    members = savedMembers;
    songVoiceData = savedSongVoiceData;
    $('seatAlignment').value = savedSeatAlignment;

    var wb = XLSX.utils.book_new();
    var ws = XLSX.utils.aoa_to_sheet(data);
    for (var ref in styles) {
      if (!ws[ref]) ws[ref] = { t: 's', v: '' };
      ws[ref].s = styles[ref];
    }
    ws['!merges'] = merges;
    var globalMaxCols = 0;
    allPatterns.forEach(function (p) {
      p.grid.forEach(function (r) { if (r.length > globalMaxCols) globalMaxCols = r.length; });
    });
    var globalTotalXlCols = 2 + globalMaxCols * 2;
    ws['!cols'] = [];
    for (var c = 0; c < globalTotalXlCols; c++) ws['!cols'].push({ wch: 4 });
    ws['!rows'] = [];
    for (var r = 0; r < data.length; r++) ws['!rows'].push({ hpt: 26 });
    XLSX.utils.book_append_sheet(wb, ws, '全パターン');
    XLSX.writeFile(wb, exportFileName('全パターン一覧', 'xlsx'));
    toast('全パターン(1シート)出力完了');
  }

  /* ═══════════ Toast ═══════════ */
  function toast(msg) {
    var el = $('toast');
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(toast._timer);
    toast._timer = setTimeout(function () { el.classList.remove('show'); }, 2500);
  }

  /* ═══════════ Restore ═══════════ */
  function loadSavedState() {
    // 起動時は必ずまっさらな編集中シートを表示する。
    // localStorage の「配置を保存」は残しているが、自動復元は行わない。
    // 保存したプロジェクトを使いたい場合は「ファイルから復元」からJSONを読み込む。
    grid = [];
    selectedCells = [];
    activeSwatch = '';
    songVoiceData = { songs: [], activeSongId: null, showOnStage: false };
    currentPattern = -1;
    $('patternName').value = '配置パターン 1';
    renderPatternTabs();
    renderStage();
    updateUndoButton();
  }


  /* ═══════════ v66 Member List Builder ═══════════ */
  var mbAttendance = [], mbMaster = [], mbMerged = [], mbManual = [], mbExcluded = [], mbParts = ['S','A','T','B'], mbSheetOrder = [], mbSeq = 1;
  function mbQ(s){ return document.querySelector(s); }
  function mbQA(s){ return Array.prototype.slice.call(document.querySelectorAll(s)); }
  function mbNorm(v){ return String(v == null ? '' : v).replace(/\u3000/g,' ').trim().replace(/\s+/g,' '); }
  function mbKey(v){ return mbNorm(v).replace(/\s/g,''); }
  function mbMode(){ var e=mbQ('input[name="mbMode"]:checked'); return e ? e.value : 'basic'; }
  function mbTarget(){ var e=mbQ('input[name="mbTarget"]:checked'); return e ? e.value : 'all'; }
  function mbEsc(s){ return String(s == null ? '' : s).replace(/[&<>\"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;'}[c];}); }
  function mbStatus(el,text,kind){ if(!el)return; el.className='mb-status'+(kind?' '+kind:''); el.textContent=text; }
  function mbId(prefix){ return prefix+'_'+(mbSeq++); }
  function openMemberBuilder(){ $('memberBuilderModal').style.display='flex'; mbRender(); }
  function closeMemberBuilder(){ $('memberBuilderModal').style.display='none'; }
  function mbReadCsv(file){
    return file.arrayBuffer().then(function(buf){
      var text; try{text=new TextDecoder('shift_jis').decode(buf);}catch(e){text=new TextDecoder('utf-8').decode(buf);}
      var wb=XLSX.read(text,{type:'string'}), ws=wb.Sheets[wb.SheetNames[0]];
      return XLSX.utils.sheet_to_json(ws,{defval:'',raw:false}).map(function(r){
        var vals=Object.values(r); return {name:mbNorm(r['名前'] != null?r['名前']:vals[0]),group:mbNorm(r['所属'] != null?r['所属']:vals[1]),gender:mbNorm(r['性別'] != null?r['性別']:vals[2]),attend:mbNorm(r['出欠'] != null?r['出欠']:vals[3])};
      }).filter(function(x){return x.name;});
    });
  }
  function mbReadMaster(file){
    return file.arrayBuffer().then(function(buf){
      var wb=XLSX.read(buf,{type:'array'}), out=[];
      wb.SheetNames.forEach(function(sheetName){
        XLSX.utils.sheet_to_json(wb.Sheets[sheetName],{defval:'',raw:false}).forEach(function(r){
          var hs=Object.keys(r); function pref(p){var h=hs.find(function(x){return mbNorm(x).indexOf(p)===0;});return h?r[h]:'';}
          var name=mbNorm(pref('名前') || r[hs[0]]); if(!name)return;
          out.push({name:name,basePart:mbNorm(pref('パート')||sheetName),height:mbNorm(pref('身長')),front:mbNorm(pref('最前列')),nickname:mbNorm(pref('ニックネーム'))});
        });
      }); return out;
    });
  }
  function mbRebuild(){
    var participants=mbAttendance.filter(function(x){return x.attend==='参加';}), map=new Map();
    mbMaster.forEach(function(m){var k=mbKey(m.name);if(!map.has(k))map.set(k,[]);map.get(k).push(m);});
    mbMerged=participants.map(function(a){var c=map.get(mbKey(a.name))||[],m=c.length===1?c[0]:null;return Object.assign({},a,{_mbid:mbId('csv'),source:'csv',matched:!!m,duplicate:c.length>1,basePart:m?m.basePart:'',height:m?m.height:'',front:m?m.front:'',nickname:m?m.nickname:'',customPart:m?m.basePart:''});});
    mbExcluded=[]; mbSheetOrder=[]; ['memberFile','importProject','mbCsvFile','mbMasterFile'].forEach(function(id){if($(id))$(id).value='';}); $('songVoiceModalBody').textContent=''; mbRender();
  }
  function mbActiveAll(){ return mbMerged.concat(mbManual).filter(function(x){return mbExcluded.indexOf(x._mbid)<0;}); }
  function mbFiltered(){
    var all=mbActiveAll(); if(mbMode()==='basic')return all;
    return all.filter(function(x){var t=mbTarget();return t==='all'||(t==='female'&&x.group==='女声')||(t==='male'&&x.group==='男声')||x.source==='manual'&&!x.group;});
  }
  function mbVisible(){var list=mbFiltered(),p=$('mbBaseFilter').value;return p?list.filter(function(x){return x.basePart===p;}):list;}
  function mbRenderFilter(){
    var sel=$('mbBaseFilter'),cur=sel.value,available=Array.from(new Set(mbActiveAll().map(function(x){return x.basePart;}).filter(Boolean))),std=['S','A','T','B'];
    var ordered=std.filter(function(p){return available.indexOf(p)>=0;}).concat(available.filter(function(p){return std.indexOf(p)<0;}));
    sel.innerHTML='<option value="">すべて表示（絞り込み解除）</option>'+ordered.map(function(p){return '<option value="'+mbEsc(p)+'">'+mbEsc(p)+'</option>';}).join(''); sel.value=ordered.indexOf(cur)>=0?cur:'';
  }
  function mbRenderParts(){
    var box=$('mbPartList'); box.innerHTML=''; mbParts.forEach(function(p){var chip=document.createElement('span');chip.className='mb-part-chip';var b=document.createElement('b');b.textContent=p;chip.appendChild(b);
      if(['S','A','T','B'].indexOf(p)<0){var del=document.createElement('button');del.className='secondary';del.textContent='×';del.title=p+' を削除';del.onclick=function(){mbParts=mbParts.filter(function(x){return x!==p;});mbMerged.concat(mbManual).forEach(function(x){if(x.customPart===p)x.customPart='';});mbSheetOrder=mbSheetOrder.filter(function(x){return x!==p;});mbRender();};chip.appendChild(del);} box.appendChild(chip);});
  }
  function mbUsedParts(){return Array.from(new Set(mbFiltered().map(function(x){return mbMode()==='basic'?x.basePart:x.customPart;}).filter(Boolean)));}
  function mbSyncOrder(){var used=mbUsedParts();mbSheetOrder=mbSheetOrder.filter(function(p){return used.indexOf(p)>=0;});var miss=used.filter(function(p){return mbSheetOrder.indexOf(p)<0;});if(!mbSheetOrder.length){var std=['S','A','T','B'];mbSheetOrder=std.filter(function(p){return used.indexOf(p)>=0;}).concat(used.filter(function(p){return std.indexOf(p)<0;}));}else miss.forEach(function(p){mbSheetOrder.push(p);});}
  function mbMoveOrder(p,d){var i=mbSheetOrder.indexOf(p),j=i+d;if(i<0||j<0||j>=mbSheetOrder.length)return;var t=mbSheetOrder[i];mbSheetOrder[i]=mbSheetOrder[j];mbSheetOrder[j]=t;mbRenderOrder();}
  function mbRenderOrder(){mbSyncOrder();var box=$('mbSheetOrder');box.innerHTML='';if(!mbSheetOrder.length){box.textContent='出力対象のパートがまだありません。';return;}mbSheetOrder.forEach(function(p,i){var c=document.createElement('span');c.className='mb-part-chip';var b=document.createElement('b');b.textContent=p;c.appendChild(b);var u=document.createElement('button');u.className='secondary';u.textContent='↑';u.title='Excelの出力順を1つ前に移動します。';u.disabled=i===0;u.onclick=function(){mbMoveOrder(p,-1);};var d=document.createElement('button');d.className='secondary';d.textContent='↓';d.title='Excelの出力順を1つ後ろに移動します。';d.disabled=i===mbSheetOrder.length-1;d.onclick=function(){mbMoveOrder(p,1);};c.appendChild(u);c.appendChild(d);box.appendChild(c);});}
  function mbFindById(id){return mbMerged.concat(mbManual).find(function(x){return x._mbid===id;});}
  function mbExclude(id){if(mbExcluded.indexOf(id)<0)mbExcluded.push(id);mbSheetOrder=[];mbRender();}
  function mbRestore(id){mbExcluded=mbExcluded.filter(function(x){return x!==id;});mbSheetOrder=[];mbRender();}
  function mbDeleteManual(id){mbManual=mbManual.filter(function(x){return x._mbid!==id;});mbExcluded=mbExcluded.filter(function(x){return x!==id;});mbSheetOrder=[];mbRender();}
  function mbRenderExcluded(){
    var box=$('mbExcludedBox'),list=$('mbExcludedList');list.innerHTML='';
    var xs=mbExcluded.map(mbFindById).filter(Boolean); box.style.display=xs.length?'block':'none';
    xs.forEach(function(x){var chip=document.createElement('span');chip.className='mb-part-chip mb-excluded-chip';var label=document.createElement('span');label.textContent=x.name+(x.basePart?'（'+x.basePart+'）':'');var btn=document.createElement('button');btn.className='secondary';btn.textContent='元に戻す';btn.title='除外したメンバーを今回の一覧に戻します。';btn.onclick=function(){mbRestore(x._mbid);};chip.appendChild(label);chip.appendChild(btn);list.appendChild(chip);});
  }
  function mbAddManual(){
    var name=mbNorm($('mbManualName').value),part=mbNorm($('mbManualPart').value),height=mbNorm($('mbManualHeight').value),nickname=mbNorm($('mbManualNickname').value),group=$('mbManualGroup').value,front=$('mbManualFront').checked?'1':'';
    if(!name){mbStatus($('mbManualStatus'),'氏名を入力してください。','warn');return;}
    if(!part){mbStatus($('mbManualStatus'),'パートを入力してください。','warn');return;}
    var duplicate=mbActiveAll().some(function(x){return mbKey(x.name)===mbKey(name);});
    if(duplicate&&!confirm('同じ氏名のメンバーがすでに一覧にいます。追加しますか？'))return;
    if(mbParts.indexOf(part)<0)mbParts.push(part);
    mbManual.push({_mbid:mbId('manual'),source:'manual',name:name,group:group,gender:'',attend:'手動追加',matched:true,duplicate:false,basePart:part,height:height,front:front,nickname:nickname,customPart:part});
    $('mbManualName').value='';$('mbManualPart').value='';$('mbManualHeight').value='';$('mbManualNickname').value='';$('mbManualGroup').value='';$('mbManualFront').checked=false;
    mbStatus($('mbManualStatus'),'「'+name+'」を今回のメンバー一覧に追加しました。','ok');mbSheetOrder=[];mbRender();
  }
  function mbRender(){
    mbRenderFilter();mbRenderParts();mbRenderExcluded();var all=mbFiltered(),list=mbVisible(),parts=mbAttendance.filter(function(x){return x.attend==='参加';}),female=parts.filter(function(x){return x.group==='女声';}).length,male=parts.filter(function(x){return x.group==='男声';}).length;
    var partCounts={}; all.forEach(function(x){var p=mbMode()==='basic'?x.basePart:x.customPart;if(p)partCounts[p]=(partCounts[p]||0)+1;});
    mbSyncOrder(); var orderedParts=mbSheetOrder.filter(function(p){return partCounts[p];}).concat(Object.keys(partCounts).filter(function(p){return mbSheetOrder.indexOf(p)<0;}));
    $('mbPartSummary').innerHTML = orderedParts.map(function(p){return '<span><b>'+mbEsc(p)+'</b> '+partCounts[p]+'名</span>';}).join('') + (all.length ? '<strong>合計 '+all.length+'名</strong>' : '');
    var pills=['CSV参加 '+parts.length+'名','女声 '+female+'名','男声 '+male+'名'];if(mbManual.length)pills.push('手動追加 '+mbManual.length+'名');if(mbExcluded.length)pills.push('除外 '+mbExcluded.length+'名');pills.push('今回の一覧 '+all.length+'名');if($('mbBaseFilter').value)pills.push('表示中 '+list.length+'名');$('mbSummary').innerHTML=pills.map(function(x){return '<span class="mb-pill">'+x+'</span>';}).join('');
    var unresolved=all.filter(function(x){return !x.matched||x.duplicate;});if(!mbAttendance.length||!mbMaster.length)mbStatus($('mbMatchStatus'),'2つのファイルを読み込むと照合結果を表示します。');else if(unresolved.length)mbStatus($('mbMatchStatus'),'要確認：基本情報未確認または同名候補 '+unresolved.length+'名','warn');else mbStatus($('mbMatchStatus'),'今回の一覧 '+all.length+'名を確認できます。','ok');
    $('mbCustomHead').style.display=mbMode()==='custom'?'':'none';var tb=$('mbTbody');tb.innerHTML='';if(!list.length){tb.innerHTML='<tr><td colspan="9">対象者がいません。</td></tr>';}else list.forEach(function(x){var tr=document.createElement('tr');if(!x.matched)tr.className='unmatched';if(x.source==='manual')tr.className+=(tr.className?' ':'')+'mb-manual-row';var opts=mbParts.map(function(p){return '<option value="'+mbEsc(p)+'"'+(x.customPart===p?' selected':'')+'>'+mbEsc(p)+'</option>';}).join('');var sourceLabel=x.source==='manual'?'手動追加':(x.duplicate?'⚠ 同名複数':x.matched?'✓':'⚠ 未照合');var action=x.source==='manual'?'<button class="secondary mb-delete-manual" title="手動追加したメンバーを今回の一覧から削除します。" data-id="'+x._mbid+'">削除</button>':'<button class="secondary mb-exclude" title="このメンバーを今回の出演者一覧から除外します。" data-id="'+x._mbid+'">除外</button>';tr.innerHTML='<td>'+mbEsc(x.name)+'</td><td>'+mbEsc(x.group||'—')+'</td><td>'+mbEsc(x.basePart||'—')+'</td>'+(mbMode()==='custom'?'<td><select class="mb-custom-part" data-id="'+x._mbid+'"><option value="">未設定</option>'+opts+'</select></td>':'')+'<td>'+mbEsc(x.height)+'</td><td>'+mbEsc(x.front)+'</td><td>'+mbEsc(x.nickname)+'</td><td>'+sourceLabel+'</td><td class="mb-row-action">'+action+'</td>';tb.appendChild(tr);});
    mbQA('.mb-custom-part').forEach(function(sel){sel.onchange=function(){var x=mbFindById(sel.dataset.id);if(x)x.customPart=sel.value;mbUpdateFinal();};});mbQA('.mb-exclude').forEach(function(btn){btn.onclick=function(){mbExclude(btn.dataset.id);};});mbQA('.mb-delete-manual').forEach(function(btn){btn.onclick=function(){if(confirm('この手動追加メンバーを削除しますか？'))mbDeleteManual(btn.dataset.id);};}); mbUpdateFinal();
  }
  function mbUpdateFinal(){mbRenderOrder();var list=mbFiltered(),unresolved=list.filter(function(x){return !x.matched||x.duplicate;}),noPart=list.filter(function(x){return !(mbMode()==='basic'?x.basePart:x.customPart);}),ok=list.length&&unresolved.length===0&&noPart.length===0;$('mbUseStage').disabled=!ok;$('mbExportExcel').disabled=!ok;$('mbExportCsv').disabled=!ok;if(!list.length)mbStatus($('mbFinalStatus'),'対象者がいません。','warn');else if(unresolved.length)mbStatus($('mbFinalStatus'),'基本情報を確認できない人が '+unresolved.length+'名います。','warn');else if(noPart.length)mbStatus($('mbFinalStatus'),'今回のパートが未設定の人が '+noPart.length+'名います。','warn');else mbStatus($('mbFinalStatus'),list.length+'名のメンバー一覧を使用・出力できます。','ok');}
  function mbRows(){return mbFiltered().map(function(x){return {'名前':x.name,'パート':mbMode()==='basic'?x.basePart:x.customPart,'身長':x.height,'最前列':x.front,'ニックネーム':x.nickname};});}
  function mbBuildWorkbook(){var rows=mbRows(),wb=XLSX.utils.book_new();mbSyncOrder();var found=Array.from(new Set(rows.map(function(r){return r['パート'];}))),ordered=mbSheetOrder.filter(function(p){return found.indexOf(p)>=0;}).concat(found.filter(function(p){return mbSheetOrder.indexOf(p)<0;}));ordered.forEach(function(part){var data=rows.filter(function(r){return r['パート']===part;}),ws=XLSX.utils.json_to_sheet(data,{header:['名前','パート','身長','最前列','ニックネーム']});ws['!cols']=[{wch:22},{wch:12},{wch:10},{wch:10},{wch:18}];XLSX.utils.book_append_sheet(wb,ws,String(part).slice(0,31)||'未設定');});return wb;}
  function mbGeneratedFile(){var arr=XLSX.write(mbBuildWorkbook(),{bookType:'xlsx',type:'array'});return new File([arr],'stage_member_list.xlsx',{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});}
  function mbUseInStage(){var file=mbGeneratedFile();closeMemberBuilder();handleMemberFile({target:{files:[file],value:''}});}
  function initMemberBuilder(){
    $('memberBuilderButton').addEventListener('click',openMemberBuilder);$('memberBuilderClose').addEventListener('click',closeMemberBuilder);$('memberBuilderModal').addEventListener('click',function(e){if(e.target===$('memberBuilderModal'))closeMemberBuilder();});
    $('mbCsvFile').addEventListener('change',function(e){var f=e.target.files[0];if(!f)return;var epoch=webRestoreEpoch;mbReadCsv(f).then(function(v){if(!webMayApply(epoch))return;mbAttendance=v;mbManual=[];mbExcluded=[];mbStatus($('mbLoadStatus'),'出欠CSVを読み込みました。基本メンバー情報も選択してください。');if(mbMaster.length)mbRebuild();}).catch(function(err){mbStatus($('mbLoadStatus'),'CSVエラー: '+err.message,'bad');});});
    $('mbMasterFile').addEventListener('change',function(e){var f=e.target.files[0];if(!f)return;var epoch=webRestoreEpoch;mbReadMaster(f).then(function(v){if(!webMayApply(epoch))return;mbMaster=v;mbStatus($('mbLoadStatus'),'基本メンバー情報を読み込みました。出欠CSVも選択してください。');if(mbAttendance.length)mbRebuild();}).catch(function(err){mbStatus($('mbLoadStatus'),'Excelエラー: '+err.message,'bad');});});
    mbQA('input[name="mbMode"]').forEach(function(r){r.addEventListener('change',function(){$('mbCustomOptions').style.display=mbMode()==='custom'?'block':'none';mbSheetOrder=[];mbRender();});});mbQA('input[name="mbTarget"]').forEach(function(r){r.addEventListener('change',function(){mbSheetOrder=[];mbRender();});});
    $('mbBaseFilter').addEventListener('change',mbRender);$('mbClearFilter').addEventListener('click',function(){$('mbBaseFilter').value='';mbRender();});$('mbShowFinal').addEventListener('click',function(){$('mbBaseFilter').value='';mbRender();$('mbTbody').closest('.mb-table-wrap').scrollTop=0;mbStatus($('mbMatchStatus'),'今回STAGEへ渡すオンステメンバー全員を表示しています。','ok');});$('mbAddPart').addEventListener('click',function(){var p=mbNorm($('mbNewPart').value);if(p&&mbParts.indexOf(p)<0)mbParts.push(p);$('mbNewPart').value='';mbRender();});$('mbManualAdd').addEventListener('click',mbAddManual);
    $('mbExportExcel').addEventListener('click',function(){XLSX.writeFile(mbBuildWorkbook(),'stage_member_list.xlsx');});$('mbExportCsv').addEventListener('click',function(){var ws=XLSX.utils.json_to_sheet(mbRows()),csv='\uFEFF'+XLSX.utils.sheet_to_csv(ws),blob=new Blob([csv],{type:'text/csv;charset=utf-8'}),a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download='stage_member_list_check.csv';a.click();setTimeout(function(){URL.revokeObjectURL(a.href);},0);});$('mbUseStage').addEventListener('click',mbUseInStage);mbRenderParts();
  }


  window.StageProject = Object.freeze({
    snapshot: buildProjectData,
    // Read-only visual snapshot. Do not expose member lists or internal member IDs.
    viewSheet: function(){
      var maxCols = grid.reduce(function(max,row){return Math.max(max,row.length);},0), alignment=seatAlignment();
      return {
        name: $('patternName').value || '配置パターン',
        flatFirst: $('flatFirst').checked,
        seatAlignment: seatAlignment(),
        grid: grid.map(function(row){return row.map(function(cell,index){
          var voice = getVoiceVisualForCell(cell), part = getPartInfo(cell.part);
          var visual = voice || part;
          return {name: cell.name || '', part: cell.part || '', voice: voice ? voice.label : '',
            color: visual ? safeStageColor(visual.color) : '#ffffff',
            pattern: visual ? visual.pattern || 'solid' : 'solid', center: centerMarkForSeat(maxCols,row.length,index,alignment)};
        });})
      };
    },
    restore: function(data){ restoreProjectData(data,true); },
    exportJSON: handleExportProject
  });
  /* ═══════════ Boot ═══════════ */
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
