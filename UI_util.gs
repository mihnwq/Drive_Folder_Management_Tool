function ui_Root(value) {
  return FolderUtil.folder(value);
}

function ui_Children(id, token) {
  return FolderUtil.children(id, token);
}

function ui_Permissions(ids) {
  if (!Array.isArray(ids) || !ids.length || ids.length > 8) {
    throw new Error('Lot invalid.');
  }

  return ids.map(id => {
    try {
      return { id, permissions: FolderUtil.permissions(id) };
    } catch (error) {
      return { id, error: error.message };
    }
  });
}

function historySheet_(create) {
  const props = PropertiesService.getUserProperties();
  const id = props.getProperty('DRIVE_MANAGER_HISTORY');

  if (id) return SpreadsheetApp.openById(id).getSheets()[0];
  if (!create) return null;

  const book = SpreadsheetApp.create('Drive Manager - Istoric');
  const sheet = book.getSheets()[0];

  sheet.setName('Operatii');
  sheet.appendRow([
    'Cheie', 'Data', 'Autor', 'Actiune', 'Cale', 'Email',
    'Anterior', 'Solicitat', 'Status', 'Detalii', 'Element ID'
  ]);
  sheet.setFrozenRows(1);
  props.setProperty('DRIVE_MANAGER_HISTORY', book.getId());

  return sheet;
}

function safeCell_(value) {
  const text = String(value == null ? '' : value).slice(0, 10000);
  return /^[\s]*[=+@-]/.test(text) ? "'" + text : text;
}

function ui_MutateMany(requests) {
  if (!Array.isArray(requests) || !requests.length || requests.length > 8) {
    throw new Error('Lot invalid.');
  }

  const operations = requests.map(request => {
    if (!request || !/^[\w-]{16,100}$/.test(request.key || '')) {
      throw new Error('Cheie de operatie invalida.');
    }

    const id = FolderUtil.id(request.id);
    const action = request.action;
    const role = String(request.role || '');
    const email = String(request.email || '').trim().toLowerCase();
    const permissionId = String(request.permissionId || '');
    const term = String(request.term || '').trim();

    if (action === 'ROLE') {
      if (
        !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) ||
        !permissionId ||
        !['reader', 'commenter', 'writer', 'REMOVE'].includes(role)
      ) {
        throw new Error('Permisiune, email sau rol invalid.');
      }
    } else if (action !== 'TRASH' || !term) {
      throw new Error('Actiune sau text de cautare invalid.');
    }

    return {
      id, action, role, email, permissionId, term,
      key: request.key,
      path: String(request.path || id)
    };
  });

  if (new Set(operations.map(r => r.key)).size !== operations.length) {
    throw new Error('Chei duplicate in lot.');
  }

  const lock = LockService.getUserLock();
  lock.waitLock(30000);

  try {
    const sheet = historySheet_(true);
    const lastRow = sheet.getLastRow();
    const actor = Session.getEffectiveUser().getEmail();
    const results = new Array(operations.length);
    const pending = [];

    operations.forEach((op, index) => {
      const found = sheet.getRange(1, 1, lastRow, 1)
        .createTextFinder(op.key)
        .matchCase(true)
        .matchEntireCell(true)
        .findNext();

      if (found) {
        const row = sheet.getRange(found.getRow(), 9, 1, 2).getDisplayValues()[0];
        results[index] = {
          status: row[0],
          message: row[1],
          replay: true
        };
      } else {
        pending.push({ op, index });
      }
    });

    if (!pending.length) return results;

    const first = lastRow + 1;
    const neededRows = first + pending.length - 1 - sheet.getMaxRows();

    if (neededRows > 0) {
      sheet.insertRowsAfter(sheet.getMaxRows(), neededRows);
    }

    sheet.getRange(first, 1, pending.length, 11).setValues(
      pending.map(({ op }) => [
        op.key, new Date().toISOString(), actor, op.action, op.path,
        op.email, '', op.role, 'IN_CURS', 'Rezultat neconfirmat.', op.id
      ].map(safeCell_))
    );
    SpreadsheetApp.flush();

    for (const [position, entry] of pending.entries()) {
      const { op, index } = entry;
      let result;

      try {
        result = op.action === 'ROLE'
          ? FolderUtil.change(op.id, op.permissionId, op.email, op.role)
          : FolderUtil.trash(op.id, op.term);
      } catch (error) {
        result = {
          status: 'EROARE',
          message: error.message || String(error)
        };
      }

      sheet.getRange(first + position, 7, 1, 4).setValues([[
        result.before || '', op.role, result.status, result.message
      ].map(safeCell_)]);
      results[index] = result;
    }

    SpreadsheetApp.flush();
    return results;
  } finally {
    lock.releaseLock();
  }
}

function ui_History(before) {
  const sheet = historySheet_(false);

  if (!sheet) return { rows: [], next: null, url: '' };

  const last = sheet.getLastRow();
  const end = before == null
    ? last
    : Math.min(last, Math.max(1, Math.floor(Number(before) || 1)));
  const count = Math.min(100, Math.max(0, end - 1));
  const start = end - count + 1;

  return {
    rows: count ? sheet.getRange(start, 1, count, 11).getDisplayValues().reverse() : [],
    next: start > 2 ? start - 1 : null,
    url: sheet.getParent().getUrl()
  };
}