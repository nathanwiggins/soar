function createAgenda(title, description) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Agendas');
  const creatorId = getCurrentUserIdByEmail(normalizeEmail(getCurrentUser()));

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const headerIndex = getHeaderIndex(headers);
  const newRow = new Array(headers.length).fill('');

  if (headerIndex.Agenda_ID !== undefined) newRow[headerIndex.Agenda_ID] = generateNextId('Agendas', 'A');
  if (headerIndex.Title !== undefined) newRow[headerIndex.Title] = title.toString().trim();
  if (headerIndex.Description !== undefined) newRow[headerIndex.Description] = (description || '').toString().trim();
  if (headerIndex.Creator_ID !== undefined) newRow[headerIndex.Creator_ID] = creatorId;
  if (headerIndex.Created_Date !== undefined) newRow[headerIndex.Created_Date] = new Date();

  appendRows(sheet, [newRow]);
  invalidateTableCache('Agendas');

  const createdAgenda = {};
  headers.forEach((header, index) => {
    const val = newRow[index];
    createdAgenda[header] = val instanceof Date ? val.toISOString() : val;
  });

  return JSON.stringify({ success: true, agenda: createdAgenda });
}

function createAgendaSession(agendaId, sessionDate, contentJson) {
  const currentUserId = getCurrentUserIdByEmail(normalizeEmail(getCurrentUser()));
  const agendasData = getTableData('Agendas');
  const agenda = agendasData.find(a => a.Agenda_ID === agendaId);
  if (!agenda) return JSON.stringify({ success: false, error: 'Agenda not found.' });

  const creatorId = (agenda.Creator_ID || '').toString().trim();
  if (creatorId !== (currentUserId || '').toString().trim()) {
    return JSON.stringify({ success: false, error: 'Only the agenda creator may create sessions.' });
  }

  let sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sessions');
  if (!sheet) {
    sheet = SpreadsheetApp.getActiveSpreadsheet().insertSheet('Sessions');
    sheet.appendRow(['Session_ID', 'Agenda_ID', 'Session_Date', 'Content_JSON', 'Created_Date']);
  }

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const headerIndex = getHeaderIndex(headers);
  const newRow = new Array(headers.length).fill('');

  if (headerIndex.Session_ID !== undefined) newRow[headerIndex.Session_ID] = generateNextId('Sessions', 'AS');
  if (headerIndex.Agenda_ID !== undefined) newRow[headerIndex.Agenda_ID] = agendaId;
  if (headerIndex.Session_Date !== undefined) newRow[headerIndex.Session_Date] = sessionDate ? new Date(sessionDate + 'T00:00:00') : '';
  if (headerIndex.Content_JSON !== undefined) newRow[headerIndex.Content_JSON] = contentJson || '[]';
  if (headerIndex.Created_Date !== undefined) newRow[headerIndex.Created_Date] = new Date();

  appendRows(sheet, [newRow]);
  invalidateTableCache('Sessions');

  const createdSession = {};
  headers.forEach((header, index) => {
    const val = newRow[index];
    createdSession[header] = val instanceof Date ? val.toISOString() : val;
  });

  return JSON.stringify({ success: true, session: createdSession });
}

function updateAgendaSession(sessionId, sessionDate, contentJson, baseSession) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sessions');
  if (!sheet) return JSON.stringify({ success: false, error: 'Session not found.' });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const headerIndex = getHeaderIndex(headers);

    const rowIndex = data.findIndex((row, i) => i > 0 && row[headerIndex.Session_ID] === sessionId);
    if (rowIndex < 0) return JSON.stringify({ success: false, error: 'This session no longer exists. It may have been deleted by someone else.' });

    let contentToSave = contentJson || '[]';
    let dateToSave = sessionDate || '';
    let merged = false;
    const conflicts = [];

    if (baseSession && typeof baseSession === 'object') {
      const baseContent = parseAgendaContent(baseSession.contentJson);
      const localContent = parseAgendaContent(contentJson);
      const remoteContent = parseAgendaContent(headerIndex.Content_JSON !== undefined ? data[rowIndex][headerIndex.Content_JSON] : '[]');
      const remoteContentChanged = stableStringify(baseContent) !== stableStringify(remoteContent);
      const localContentChanged = stableStringify(baseContent) !== stableStringify(localContent);
      if (remoteContentChanged && localContentChanged) {
        merged = true;
        contentToSave = JSON.stringify(mergeAgendaContent(baseContent, localContent, remoteContent, conflicts));
      } else if (remoteContentChanged) {
        contentToSave = JSON.stringify(remoteContent);
      }

      const baseDate = (baseSession.sessionDate || '').toString();
      const remoteDateValue = headerIndex.Session_Date !== undefined ? serializeDateOnlyForClient(data[rowIndex][headerIndex.Session_Date]) : '';
      const remoteDate = (remoteDateValue || '').toString();
      if (remoteDate !== baseDate) {
        if (dateToSave !== baseDate && dateToSave !== remoteDate) merged = true;
        dateToSave = mergeAgendaValue(baseDate, dateToSave, remoteDate, conflicts, 'You and another person both changed the session date; your date was kept.');
      }
    }

    const updatedRow = data[rowIndex].slice();
    if (headerIndex.Session_Date !== undefined) updatedRow[headerIndex.Session_Date] = dateToSave ? new Date(dateToSave + 'T00:00:00') : '';
    if (headerIndex.Content_JSON !== undefined) updatedRow[headerIndex.Content_JSON] = contentToSave;

    updateRowValues(sheet, rowIndex + 1, updatedRow);
    invalidateTableCache('Sessions');

    const updatedSession = {};
    headers.forEach((header, index) => {
      const val = updatedRow[index];
      updatedSession[header] = val instanceof Date ? val.toISOString() : val;
    });

    return JSON.stringify({ success: true, session: updatedSession, merged, conflicts: uniqueAgendaMessages(conflicts) });
  } finally {
    lock.releaseLock();
  }
}

function getAgendaDetails(agendaId) {
  const normalizedAgendaId = agendaId ? agendaId.toString().trim() : '';
  if (!normalizedAgendaId) return JSON.stringify({ success: false, error: 'Agenda ID is required.' });

  const agenda = getTableData('Agendas').find((row) => (row.Agenda_ID || '').toString().trim() === normalizedAgendaId);
  if (!agenda) return JSON.stringify({ success: false, removed: true, error: 'This agenda no longer exists.' });

  const currentUserId = (getCurrentUserIdByEmail(normalizeEmail(getCurrentUser())) || '').toString().trim();
  const shares = getTableData('Sharing')
    .filter((row) => (row.Agenda_ID || '').toString().trim() === normalizedAgendaId)
    .map((row) => ({ Agenda_ID: normalizedAgendaId, User_ID: (row.User_ID || '').toString().trim() }))
    .filter((share) => share.User_ID);
  const isCreator = (agenda.Creator_ID || '').toString().trim() === currentUserId;
  const isShared = shares.some((share) => share.User_ID === currentUserId);
  if (!isCreator && !isShared) {
    return JSON.stringify({ success: false, removed: true, error: 'You no longer have access to this agenda.' });
  }

  const normalizedAgenda = {};
  Object.keys(agenda).forEach((key) => { normalizedAgenda[key] = normalizeValueForClient(agenda[key]); });
  const sessions = JSON.parse(getAgendaSessions(normalizedAgendaId)).sessions || [];

  return JSON.stringify({ success: true, agenda: normalizedAgenda, sessions, shares });
}

function parseAgendaContent(contentJson) {
  if (Array.isArray(contentJson)) return contentJson;
  try {
    const parsed = JSON.parse(contentJson || '[]');
    return Array.isArray(parsed) ? parsed : [];
  } catch (error) {
    return [];
  }
}

function stableStringify(value) {
  if (Array.isArray(value)) return '[' + value.map(stableStringify).join(',') + ']';
  if (value && typeof value === 'object') {
    return '{' + Object.keys(value).sort().map((key) => JSON.stringify(key) + ':' + stableStringify(value[key])).join(',') + '}';
  }
  return JSON.stringify(value === undefined ? null : value);
}

function uniqueAgendaMessages(messages) {
  return messages.filter((message, index) => messages.indexOf(message) === index);
}

function newAgendaId() {
  return Date.now().toString() + Math.floor(Math.random() * 1000).toString().padStart(3, '0');
}

function mergeAgendaValue(baseValue, localValue, remoteValue, conflicts, conflictMessage) {
  const base = stableStringify(baseValue);
  const local = stableStringify(localValue);
  const remote = stableStringify(remoteValue);
  if (local === remote || remote === base) return localValue;
  if (local === base) return remoteValue;
  if (conflictMessage) conflicts.push(conflictMessage);
  return localValue;
}

function indexAgendaContent(headers) {
  const index = { headerOrder: [], headerFields: {}, items: {}, itemOrder: {} };
  const headerCounts = {};
  const itemCounts = {};
  const uniqueKey = (rawId, counts) => {
    counts[rawId] = (counts[rawId] || 0) + 1;
    return counts[rawId] > 1 ? rawId + '#' + counts[rawId] : rawId;
  };
  const hasId = (entry) => entry.id !== undefined && entry.id !== null && entry.id !== '';

  headers.forEach((header, headerPosition) => {
    if (!header || typeof header !== 'object') return;
    const headerKey = uniqueKey(hasId(header) ? String(header.id) : 'header-' + headerPosition, headerCounts);
    const fields = {};
    Object.keys(header).forEach((key) => {
      if (key !== 'items') fields[key] = header[key];
    });
    index.headerOrder.push(headerKey);
    index.headerFields[headerKey] = fields;
    index.itemOrder[headerKey] = [];

    (Array.isArray(header.items) ? header.items : []).forEach((item, itemPosition) => {
      if (!item || typeof item !== 'object') return;
      const itemKey = uniqueKey(hasId(item) ? String(item.id) : 'item-' + headerPosition + '-' + itemPosition, itemCounts);
      index.items[itemKey] = { value: item, parent: headerKey };
      index.itemOrder[headerKey].push(itemKey);
    });
  });
  return index;
}

function mergeAgendaSequence(baseSequence, localSequence, remoteSequence, members) {
  const orderChanged = (sequence) => {
    const sequenceSet = new Set(sequence);
    const baseSet = new Set(baseSequence);
    const sequenceCommon = sequence.filter((key) => baseSet.has(key));
    const baseCommon = baseSequence.filter((key) => sequenceSet.has(key));
    return JSON.stringify(sequenceCommon) !== JSON.stringify(baseCommon);
  };
  const useRemote = !orderChanged(localSequence) && orderChanged(remoteSequence);
  const primary = useRemote ? remoteSequence : localSequence;
  const secondary = useRemote ? localSequence : remoteSequence;

  const result = [];
  primary.forEach((key) => {
    if (members.has(key) && !result.includes(key)) result.push(key);
  });
  secondary.forEach((key, position) => {
    if (!members.has(key) || result.includes(key)) return;
    const hasFollowingAnchor = secondary.slice(position + 1).some((nextKey) => result.includes(nextKey));
    if (!hasFollowingAnchor) {
      result.push(key);
      return;
    }
    let insertAt = -1;
    for (let i = position - 1; i >= 0; i--) {
      const anchor = result.indexOf(secondary[i]);
      if (anchor >= 0) {
        insertAt = anchor + 1;
        break;
      }
    }
    if (insertAt < 0) {
      const followingKey = secondary.slice(position + 1).find((nextKey) => result.includes(nextKey));
      insertAt = result.indexOf(followingKey);
    }
    result.splice(insertAt, 0, key);
  });
  members.forEach((key) => {
    if (!result.includes(key)) result.push(key);
  });
  return result;
}

function mergeAgendaContent(baseHeaders, localHeaders, remoteHeaders, conflicts) {
  const base = indexAgendaContent(baseHeaders);
  const local = indexAgendaContent(localHeaders);
  const remote = indexAgendaContent(remoteHeaders);
  const sameValue = (a, b) => stableStringify(a) === stableStringify(b);
  const unionKeys = (lists) => {
    const seen = new Set();
    const keys = [];
    lists.forEach((list) => list.forEach((key) => {
      if (seen.has(key)) return;
      seen.add(key);
      keys.push(key);
    }));
    return keys;
  };

  const mergedItems = {};
  const extraItemsAfter = {};
  unionKeys([Object.keys(local.items), Object.keys(remote.items), Object.keys(base.items)]).forEach((key) => {
    const baseItem = base.items[key];
    const localItem = local.items[key];
    const remoteItem = remote.items[key];

    if (!baseItem) {
      const source = localItem || remoteItem;
      mergedItems[key] = { value: source.value, parent: source.parent };
      if (localItem && remoteItem && !sameValue(localItem.value, remoteItem.value)) extraItemsAfter[key] = [remoteItem.value];
      return;
    }
    if (!localItem && !remoteItem) return;
    if (!localItem) {
      if (sameValue(remoteItem.value, baseItem.value)) return;
      conflicts.push('An item you deleted had been edited by someone else, so it was kept.');
      mergedItems[key] = { value: remoteItem.value, parent: remoteItem.parent };
      return;
    }
    if (!remoteItem) {
      if (sameValue(localItem.value, baseItem.value)) return;
      conflicts.push('An item someone else deleted had been edited by you, so it was kept.');
      mergedItems[key] = { value: localItem.value, parent: localItem.parent };
      return;
    }

    const parent = mergeAgendaValue(baseItem.parent, localItem.parent, remoteItem.parent, conflicts, 'You and another person moved the same item to different headers; your placement was kept.');
    const localChanged = !sameValue(localItem.value, baseItem.value);
    const remoteChanged = !sameValue(remoteItem.value, baseItem.value);
    let value = localItem.value;
    if (!localChanged && remoteChanged) {
      value = remoteItem.value;
    } else if (localChanged && remoteChanged && !sameValue(localItem.value, remoteItem.value)) {
      if (localItem.value.type === 'text' && remoteItem.value.type === 'text') {
        extraItemsAfter[key] = [remoteItem.value];
        conflicts.push('You and another person edited the same text item, so both versions were kept.');
      } else {
        conflicts.push('You and another person changed the same item; your version was kept.');
      }
    }
    mergedItems[key] = { value, parent };
  });

  const headerHasItems = (headerKey) => Object.keys(mergedItems).some((key) => mergedItems[key].parent === headerKey);
  const keptHeaders = {};
  unionKeys([local.headerOrder, remote.headerOrder, base.headerOrder]).forEach((key) => {
    const baseHeader = base.headerFields[key];
    const localHeader = local.headerFields[key];
    const remoteHeader = remote.headerFields[key];

    if (!baseHeader) {
      keptHeaders[key] = localHeader || remoteHeader;
      return;
    }
    if (!localHeader && !remoteHeader) return;
    if (!localHeader) {
      if (sameValue(remoteHeader, baseHeader) && !headerHasItems(key)) return;
      conflicts.push('A header you deleted had been changed by someone else, so it was kept.');
      keptHeaders[key] = remoteHeader;
      return;
    }
    if (!remoteHeader) {
      if (sameValue(localHeader, baseHeader) && !headerHasItems(key)) return;
      conflicts.push('A header someone else deleted had been changed by you, so it was kept.');
      keptHeaders[key] = localHeader;
      return;
    }
    keptHeaders[key] = mergeAgendaValue(baseHeader, localHeader, remoteHeader, conflicts, 'You and another person renamed the same header; your title was kept.');
  });

  let recoveredHeaderKey = null;
  Object.keys(mergedItems).forEach((key) => {
    const item = mergedItems[key];
    if (keptHeaders[item.parent]) return;
    const fallbackParent = [local.items[key], remote.items[key]]
      .map((entry) => (entry ? entry.parent : null))
      .find((parentKey) => parentKey && keptHeaders[parentKey]);
    if (fallbackParent) {
      item.parent = fallbackParent;
      return;
    }
    if (!recoveredHeaderKey) {
      recoveredHeaderKey = newAgendaId();
      keptHeaders[recoveredHeaderKey] = { id: recoveredHeaderKey, title: 'Recovered items' };
      conflicts.push('Some items whose header was removed were moved to a "Recovered items" header.');
    }
    item.parent = recoveredHeaderKey;
  });

  const headerOrder = mergeAgendaSequence(base.headerOrder, local.headerOrder, remote.headerOrder, new Set(Object.keys(keptHeaders)));
  return headerOrder.map((headerKey) => {
    const members = new Set(Object.keys(mergedItems).filter((key) => mergedItems[key].parent === headerKey));
    const itemOrder = mergeAgendaSequence(base.itemOrder[headerKey] || [], local.itemOrder[headerKey] || [], remote.itemOrder[headerKey] || [], members);
    const items = [];
    itemOrder.forEach((itemKey) => {
      items.push(mergedItems[itemKey].value);
      (extraItemsAfter[itemKey] || []).forEach((extraItem) => {
        items.push(Object.assign({}, extraItem, { id: newAgendaId() }));
      });
    });
    return Object.assign({}, keptHeaders[headerKey], { items });
  });
}

function getAgendaSessions(agendaId) {
  const allSessions = getTableData('Sessions');
  const sessions = allSessions
    .filter(s => (s.Agenda_ID || '').toString().trim() === (agendaId || '').toString().trim())
    .map(s => {
      const normalized = {};
      Object.keys(s).forEach(key => { normalized[key] = normalizeValueForClient(s[key]); });
      return normalized;
    })
    .sort((a, b) => {
      const aDate = new Date(a.Session_Date || 0).getTime();
      const bDate = new Date(b.Session_Date || 0).getTime();
      return bDate - aDate;
    });
  return JSON.stringify({ success: true, sessions });
}

function deleteAgendaSession(sessionId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sessions');
  if (!sheet) return JSON.stringify({ success: false, error: 'Session not found.' });

  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const headerIndex = getHeaderIndex(headers);

  const rowIndex = data.findIndex((row, i) => i > 0 && row[headerIndex.Session_ID] === sessionId);
  if (rowIndex < 0) return JSON.stringify({ success: false, error: 'Session not found.' });

  const agendaId = (data[rowIndex][headerIndex.Agenda_ID] || '').toString().trim();
  const agendasData = getTableData('Agendas');
  const agenda = agendasData.find(a => (a.Agenda_ID || '').toString().trim() === agendaId);
  if (agenda) {
    const currentUserId = getCurrentUserIdByEmail(normalizeEmail(getCurrentUser()));
    const creatorId = (agenda.Creator_ID || '').toString().trim();
    if (creatorId !== (currentUserId || '').toString().trim()) {
      return JSON.stringify({ success: false, error: 'Only the agenda creator can delete sessions.' });
    }
  }

  deleteRowsBySheetIndexes(sheet, [rowIndex + 1]);
  invalidateTableCache('Sessions');

  return JSON.stringify({ success: true, sessionId });
}

function migrateAgendaSessionsIfNeeded() {
  const sessionsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sessions');
  if (!sessionsSheet) return;

  const agendasData = getTableData('Agendas');
  const agendasWithContent = agendasData.filter(a => {
    const content = (a.Content_JSON || '').toString().trim();
    return content && content !== '[]' && content !== '';
  });

  if (agendasWithContent.length === 0) return;

  const existingSessions = getTableData('Sessions');
  const existingSessionAgendaIds = new Set(existingSessions.map(s => (s.Agenda_ID || '').toString().trim()));

  const headers = sessionsSheet.getRange(1, 1, 1, sessionsSheet.getLastColumn()).getValues()[0];
  const headerIndex = getHeaderIndex(headers);

  const rowsToAdd = [];
  agendasWithContent.forEach(agenda => {
    const agendaId = (agenda.Agenda_ID || '').toString().trim();
    if (!agendaId || existingSessionAgendaIds.has(agendaId)) return;

    const sessionDate = agenda.Agenda_Date || agenda.Created_Date || new Date();
    const dateVal = sessionDate instanceof Date ? sessionDate : new Date(sessionDate);
    const dateStr = `${dateVal.getFullYear()}-${String(dateVal.getMonth()+1).padStart(2,'0')}-${String(dateVal.getDate()).padStart(2,'0')}`;

    const newRow = new Array(headers.length).fill('');
    if (headerIndex.Session_ID !== undefined) newRow[headerIndex.Session_ID] = generateNextId('Sessions', 'AS');
    if (headerIndex.Agenda_ID !== undefined) newRow[headerIndex.Agenda_ID] = agendaId;
    if (headerIndex.Session_Date !== undefined) newRow[headerIndex.Session_Date] = new Date(dateStr + 'T00:00:00');
    if (headerIndex.Content_JSON !== undefined) newRow[headerIndex.Content_JSON] = agenda.Content_JSON || '[]';
    if (headerIndex.Created_Date !== undefined) newRow[headerIndex.Created_Date] = new Date();
    rowsToAdd.push(newRow);
  });

  if (rowsToAdd.length > 0) {
    appendRows(sessionsSheet, rowsToAdd);
    invalidateTableCache('Sessions');
  }
}

function updateAgenda(agendaId, title, description, sharedUserIds, baseAgenda) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Agendas');
  const sharesSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sharing');
  const normalizeIds = (ids) => (Array.isArray(ids) ? ids : [])
    .map((id) => (id || '').toString().trim())
    .filter((id, index, list) => id && list.indexOf(id) === index);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let updatedAgenda;
  let sharedIdsToSave;
  let previousSharedUserIds;
  let merged = false;
  const conflicts = [];
  try {
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const headerIndex = getHeaderIndex(headers);

    const rowIndex = data.findIndex((row, i) => i > 0 && row[headerIndex.Agenda_ID] === agendaId);
    if (rowIndex < 0) return JSON.stringify({ success: false, error: 'Agenda not found.' });

    const sharesData = sharesSheet.getDataRange().getValues();
    previousSharedUserIds = [];
    const rowsToDelete = [];
    for (let i = sharesData.length - 1; i >= 1; i--) {
      if (sharesData[i][0] === agendaId) {
        previousSharedUserIds.unshift((sharesData[i][1] || '').toString().trim());
        rowsToDelete.push(i + 1);
      }
    }
    previousSharedUserIds = normalizeIds(previousSharedUserIds);

    let titleToSave = title;
    let descriptionToSave = description || '';
    sharedIdsToSave = normalizeIds(sharedUserIds);

    if (baseAgenda && typeof baseAgenda === 'object') {
      const baseTitle = (baseAgenda.title || '').toString();
      const baseDescription = (baseAgenda.description || '').toString();
      const baseSharedIds = normalizeIds(baseAgenda.sharedUserIds);
      const remoteTitle = headerIndex.Title !== undefined ? (data[rowIndex][headerIndex.Title] || '').toString() : baseTitle;
      const remoteDescription = headerIndex.Description !== undefined ? (data[rowIndex][headerIndex.Description] || '').toString() : baseDescription;

      const sameIds = (a, b) => JSON.stringify(a.slice().sort()) === JSON.stringify(b.slice().sort());
      const remoteChanged = remoteTitle !== baseTitle || remoteDescription !== baseDescription || !sameIds(previousSharedUserIds, baseSharedIds);
      const localChanged = (title || '') !== baseTitle || (description || '') !== baseDescription || !sameIds(sharedIdsToSave, baseSharedIds);
      merged = remoteChanged && localChanged;

      titleToSave = mergeAgendaValue(baseTitle, title || '', remoteTitle, conflicts, 'You and another person both changed the agenda title; your title was kept.');
      descriptionToSave = mergeAgendaValue(baseDescription, description || '', remoteDescription, conflicts, 'You and another person both changed the description; your description was kept.');

      const addedIds = sharedIdsToSave.filter((id) => !baseSharedIds.includes(id));
      const removedIds = baseSharedIds.filter((id) => !sharedIdsToSave.includes(id));
      sharedIdsToSave = normalizeIds(previousSharedUserIds.concat(addedIds)).filter((id) => !removedIds.includes(id));
    }

    const updatedRow = data[rowIndex].slice();
    if (headerIndex.Title !== undefined) updatedRow[headerIndex.Title] = titleToSave;
    if (headerIndex.Description !== undefined) updatedRow[headerIndex.Description] = descriptionToSave;

    updateRowValues(sheet, rowIndex + 1, updatedRow);
    invalidateTableCache('Agendas');

    deleteRowsBySheetIndexes(sharesSheet, rowsToDelete);
    if (sharedIdsToSave.length > 0) {
      appendRows(sharesSheet, sharedIdsToSave.map((uid) => [agendaId, uid]));
    }
    invalidateTableCache('Sharing');

    updatedAgenda = {};
    headers.forEach((header, index) => {
      const val = updatedRow[index];
      updatedAgenda[header] = val instanceof Date ? val.toISOString() : val;
    });
  } finally {
    lock.releaseLock();
  }

  const previousSharesSet = new Set(previousSharedUserIds);
  const newlySharedIds = sharedIdsToSave.filter((uid) => !previousSharesSet.has(uid));
  const currentUserId = getCurrentUserIdByEmail(normalizeEmail(getCurrentUser()));

  if (typeof sendAgendaShareNotifications === 'function') {
    sendAgendaShareNotifications(updatedAgenda, newlySharedIds, currentUserId);
  }

  return JSON.stringify({
    success: true,
    agenda: updatedAgenda,
    shares: sharedIdsToSave.map((uid) => ({ Agenda_ID: agendaId, User_ID: uid })),
    merged,
    conflicts: uniqueAgendaMessages(conflicts)
  });
}

function deleteAgenda(agendaId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Agendas');
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const headerIndex = getHeaderIndex(headers);

  const rowIndex = data.findIndex((row, i) => i > 0 && row[0] === agendaId);
  if (rowIndex < 0) return JSON.stringify({ success: false, error: 'Agenda not found.' });

  const currentUserId = getCurrentUserIdByEmail(normalizeEmail(getCurrentUser()));
  const creatorId = (data[rowIndex][headerIndex.Creator_ID] || '').toString().trim();
  if (creatorId !== (currentUserId || '').toString().trim()) {
    return JSON.stringify({ success: false, error: 'Only the agenda creator can delete this agenda.' });
  }

  deleteRowsBySheetIndexes(sheet, [rowIndex + 1]);
  invalidateTableCache('Agendas');

  const sharesSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sharing');
  const sharesData = sharesSheet.getDataRange().getValues();
  const rowsToDelete = [];
  for (let i = sharesData.length - 1; i >= 1; i--) {
    if (sharesData[i][0] === agendaId) rowsToDelete.push(i + 1);
  }
  deleteRowsBySheetIndexes(sharesSheet, rowsToDelete);
  invalidateTableCache('Sharing');

  const sessionsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sessions');
  if (sessionsSheet && sessionsSheet.getLastRow() > 1) {
    const sessionsData = sessionsSheet.getDataRange().getValues();
    const sessionsHeaders = sessionsData[0];
    const sessionsHeaderIndex = getHeaderIndex(sessionsHeaders);
    const sessionRowsToDelete = [];
    for (let i = sessionsData.length - 1; i >= 1; i--) {
      if (sessionsData[i][sessionsHeaderIndex.Agenda_ID] === agendaId) sessionRowsToDelete.push(i + 1);
    }
    deleteRowsBySheetIndexes(sessionsSheet, sessionRowsToDelete);
    invalidateTableCache('Sessions');
  }

  return JSON.stringify({ success: true, agendaId });
}