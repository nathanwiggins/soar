const TODO_PROPERTY_PREFIX = 'soar_todo:';

function getTodoPropertyKey(email) {
  const normalizedEmail = normalizeEmail(email);
  return normalizedEmail ? `${TODO_PROPERTY_PREFIX}${normalizedEmail}` : '';
}

function readTodoItems(email) {
  const key = getTodoPropertyKey(email);
  if (!key) return [];
  const raw = PropertiesService.getScriptProperties().getProperty(key);
  if (!raw) return [];
  try {
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch (e) {
    return [];
  }
}

function writeTodoItems(email, items) {
  const key = getTodoPropertyKey(email);
  if (!key) return;
  PropertiesService.getScriptProperties().setProperty(key, JSON.stringify(items));
}

function generateTodoId() {
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const key = 'soar_todo_counter';
    const props = PropertiesService.getScriptProperties();
    const counter = parseInt(props.getProperty(key) || '0', 10) + 1;
    props.setProperty(key, counter.toString());
    return 'todo-' + counter;
  } finally {
    lock.releaseLock();
  }
}

function getTodoList() {
  const email = normalizeEmail(getCurrentUser());
  if (!email) return JSON.stringify({ success: false, error: 'Not authenticated.' });
  return JSON.stringify({ success: true, items: readTodoItems(email) });
}

function saveTodoList(itemsJson) {
  const email = normalizeEmail(getCurrentUser());
  if (!email) return JSON.stringify({ success: false, error: 'Not authenticated.' });
  let items;
  try {
    items = typeof itemsJson === 'string' ? JSON.parse(itemsJson) : itemsJson;
    if (!Array.isArray(items)) throw new Error('Not an array.');
  } catch (e) {
    return JSON.stringify({ success: false, error: 'Invalid items data.' });
  }
  writeTodoItems(email, items);
  return JSON.stringify({ success: true });
}

function appendTodoTextItem(itemId, label) {
  const email = normalizeEmail(getCurrentUser());
  if (!email) return JSON.stringify({ success: false, error: 'Not authenticated.' });
  const normalizedLabel = label ? label.toString().trim() : '';
  if (!normalizedLabel) return JSON.stringify({ success: false, error: 'Item text is required.' });
  const normalizedItemId = itemId ? itemId.toString().trim() : '';

  const items = readTodoItems(email);
  if (normalizedItemId && items.some((item) => item.id === normalizedItemId)) {
    return JSON.stringify({ success: true, items });
  }

  items.push({
    id: normalizedItemId || generateTodoId(),
    type: 'text',
    label: normalizedLabel,
    linkedId: null,
    completed: false
  });
  writeTodoItems(email, items);
  return JSON.stringify({ success: true, items });
}

function addLinkedTodoItem(type, linkedId, label, itemId) {
  const email = normalizeEmail(getCurrentUser());
  if (!email) return JSON.stringify({ success: false, error: 'Not authenticated.' });
  const validTypes = ['project', 'task', 'subtask'];
  if (!validTypes.includes(type)) return JSON.stringify({ success: false, error: 'Invalid type.' });
  const normalizedLinkedId = linkedId ? linkedId.toString().trim() : '';
  const normalizedLabel = label ? label.toString().trim() : '';
  if (!normalizedLinkedId || !normalizedLabel) return JSON.stringify({ success: false, error: 'Missing linkedId or label.' });

  const items = readTodoItems(email);
  const alreadyLinked = items.some((item) => item.type === type && item.linkedId === normalizedLinkedId);
  if (alreadyLinked) return JSON.stringify({ success: true, items, alreadyLinked: true });

  const normalizedItemId = itemId ? itemId.toString().trim() : '';
  const newItem = {
    id: normalizedItemId && !items.some((item) => item.id === normalizedItemId) ? normalizedItemId : generateTodoId(),
    type,
    label: normalizedLabel,
    linkedId: normalizedLinkedId,
    completed: false
  };
  items.push(newItem);
  writeTodoItems(email, items);
  return JSON.stringify({ success: true, items });
}

function toggleTodoItemComplete(itemId, completed) {
  const email = normalizeEmail(getCurrentUser());
  if (!email) return JSON.stringify({ success: false, error: 'Not authenticated.' });

  const items = readTodoItems(email);
  const item = items.find((i) => i.id === itemId);
  if (!item) return JSON.stringify({ success: false, error: 'Item not found.' });

  item.completed = Boolean(completed);

  let linkedResult = null;
  if (item.linkedId && linkedTodoTargetExists(item.type, item.linkedId)) {
    if (item.type === 'task') {
      linkedResult = JSON.parse(updateTaskStatus(item.linkedId, completed ? 'Complete' : 'Not Started'));
    } else if (item.type === 'project') {
      linkedResult = updateProjectStatusForTodo(item.linkedId, completed ? 'Completed' : 'Not Started');
    } else if (item.type === 'subtask') {
      linkedResult = JSON.parse(updateSubtaskStatus(item.linkedId, Boolean(completed)));
    }
  }

  if (linkedResult && !linkedResult.success) {
    return JSON.stringify({ success: false, error: linkedResult.error || `Failed to update the linked ${item.type}.` });
  }

  writeTodoItems(email, items);
  return JSON.stringify({ success: true, items, task: linkedResult && linkedResult.task ? linkedResult.task : null });
}

function linkedTodoTargetExists(type, linkedId) {
  const tableByType = {
    task: { sheetName: 'Tasks', idField: 'Task_ID' },
    project: { sheetName: 'Projects', idField: 'Project_ID' },
    subtask: { sheetName: 'Subtasks', idField: 'Subtask_ID' }
  };
  const config = tableByType[type];
  const normalizedLinkedId = linkedId ? linkedId.toString().trim() : '';
  if (!config || !normalizedLinkedId) return false;
  return getTableData(config.sheetName).some((row) => (row[config.idField] || '').toString().trim() === normalizedLinkedId);
}

function updateProjectStatusForTodo(projectId, status) {
  const normalizedId = projectId ? projectId.toString().trim() : '';
  if (!normalizedId) return { success: false, error: 'Project ID is required.' };
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Projects');
  if (!sheet) return { success: false, error: 'Projects sheet was not found.' };
  try {
    const data = sheet.getDataRange().getValues();
    const headers = data[0] || [];
    const idCol = headers.indexOf('Project_ID');
    const statusCol = headers.indexOf('Status');
    if (idCol === -1 || statusCol === -1) return { success: false, error: 'Projects sheet is missing Project_ID or Status column.' };
    const rowIndex = data.findIndex((row, i) => i > 0 && (row[idCol] || '').toString().trim() === normalizedId);
    if (rowIndex < 0) return { success: false, error: 'Project not found.' };
    const updatedRow = data[rowIndex].slice();
    updatedRow[statusCol] = status;
    updateRowValues(sheet, rowIndex + 1, updatedRow);
    invalidateTableCache('Projects');
    return { success: true };
  } catch (e) {
    return { success: false, error: e && e.message ? e.message : 'Failed to update project status.' };
  }
}

function removeTodoItem(itemId) {
  const email = normalizeEmail(getCurrentUser());
  if (!email) return JSON.stringify({ success: false, error: 'Not authenticated.' });
  const items = readTodoItems(email).filter((i) => i.id !== itemId);
  writeTodoItems(email, items);
  return JSON.stringify({ success: true, items });
}

function resetTodoList() {
  const email = normalizeEmail(getCurrentUser());
  if (!email) return JSON.stringify({ success: false, error: 'Not authenticated.' });
  writeTodoItems(email, []);
  return JSON.stringify({ success: true, items: [] });
}
