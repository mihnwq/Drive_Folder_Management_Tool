function ui_Root(value) {
  return FolderUtil.folder(value);
}

function ui_Children(id, token, foldersOnly) {
  return FolderUtil.children(id, token, Boolean(foldersOnly));
}

function ui_Permissions(ids) {
  if (!Array.isArray(ids) || ids.length > 8) {
    throw new Error('Lot invalid.');
  }

  return ids.map(id => {
    try {
      return {
        id: id,
        permissions: FolderUtil.permissions(id)
      };
    } catch (e) {
      return {
        id: id,
        permissions: [],
        error: e.message
      };
    }
  });
}

function historySheet_(create) {
  const props = PropertiesService.getUserProperties();
  const id = props.getProperty('DRIVE_MANAGER_HISTORY');

  if (id) {
    return SpreadsheetApp.openById(id).getSheets()[0];
  }

  if (!create) {
    return null;
  }

  const book = SpreadsheetApp.create('Drive Manager - Istoric');
  const sheet = book.getSheets()[0];

  sheet.setName('Operatii');

  sheet.appendRow([
    'Cheie',
    'Data',
    'Autor',
    'Actiune',
    'Cale',
    'Email',
    'Anterior',
    'Solicitat',
    'Status',
    'Detalii',
    'Element ID'
  ]);

  sheet.setFrozenRows(1);

  props.setProperty('DRIVE_MANAGER_HISTORY', book.getId());

  return sheet;
}

function safeCell_(value) {
  const text = String(value == null ? '' : value);

  return /^[=+@-]/.test(text) ? "'" + text : text;
}

function ui_Mutate(request) {
  if (
    !request ||
    !/^[\w-]{16,100}$/.test(request.key || '')
  ) {
    throw new Error('Cheie operatie invalida.');
  }

  const id = FolderUtil.id(request.id);
  const action = request.action;
  const email = String(request.email || '').trim().toLowerCase();
  const role = String(request.role || '');

  if (!['ROLE', 'TRASH'].includes(action)) {
    throw new Error('Actiune invalida.');
  }

  if (
    action === 'ROLE' &&
    (
      !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) ||
      !['reader', 'commenter', 'writer', 'REMOVE'].includes(role)
    )
  ) {
    throw new Error('Email sau rol invalid.');
  }

  const lock = LockService.getUserLock();
  lock.waitLock(30000);

  try {
    const sheet = historySheet_(true);

    const found = sheet
      .getRange(1, 1, sheet.getLastRow(), 1)
      .createTextFinder(request.key)
      .matchEntireCell(true)
      .findNext();

    if (found) {
      const row = sheet
        .getRange(found.getRow(), 1, 1, 11)
        .getDisplayValues()[0];

      return {
        status: row[8],
        message:
          row[9] ||
          'Operatie deja inregistrata. Verifica starea in Drive.'
      };
    }

    const file = FolderUtil.file(id);

    const row = [
      request.key,
      new Date().toISOString(),
      Session.getEffectiveUser().getEmail(),
      action,
      String(request.path || file.name).slice(0, 10000),
      email,
      '',
      role,
      'IN_CURS',
      'Rezultatul nu este inca confirmat.',
      id
    ];

    sheet.appendRow(row.map(safeCell_));

    const index = sheet.getLastRow();

    SpreadsheetApp.flush();

    let result;

    try {
      if (action === 'ROLE') {
        result = FolderUtil.change(id, email, role);
      } else {
        const term = String(request.term || '').trim();

        if (
          !term ||
          file.mimeType === FolderUtil.folderType ||
          !file.name.includes(term)
        ) {
          throw new Error('Fisierul nu corespunde termenului de stergere.');
        }

        if (file.trashed) {
          result = {
            status: 'NIMIC',
            before: 'in cos',
            message: 'Fisierul este deja in cos.'
          };
        } else {
          if (!file.capabilities || !file.capabilities.canTrash) {
            throw new Error('Nu poti muta acest fisier in cos.');
          }

          Drive.Files.update(
            { trashed: true },
            id,
            { supportsAllDrives: true }
          );

          result = {
            status: 'OK',
            before: 'activ',
            message: 'Fisier mutat in cos.'
          };
        }
      }
    } catch (e) {
      result = {
        status: 'EROARE',
        before: '',
        message:
          e.message +
          ' Verifica starea in Drive inainte de a reincerca.'
      };
    }

    sheet.getRange(index, 7, 1, 4).setValues([
      [
        result.before || '',
        role,
        result.status,
        result.message
      ].map(safeCell_)
    ]);

    SpreadsheetApp.flush();

    return result;
  } finally {
    lock.releaseLock();
  }
}

function ui_History(offset) {
  const sheet = historySheet_(false);

  if (!sheet) {
    return {
      rows: [],
      next: null,
      url: ''
    };
  }

  offset = Math.max(0, Math.floor(Number(offset) || 0));

  const end = sheet.getLastRow() - offset;
  const count = Math.min(100, Math.max(0, end - 1));

  const rows = count
    ? sheet
        .getRange(end - count + 1, 1, count, 11)
        .getDisplayValues()
        .reverse()
    : [];

  return {
    rows: rows,
    next: end - count > 1 ? offset + count : null,
    url: sheet.getParent().getUrl()
  };
}

function ui_OpenFolder(value) {
  const folder = FolderUtil.folder(value);
  const people = FolderUtil.permissions(folder.id)
    .filter(p => p.type === 'user' && p.emailAddress)
    .sort((a, b) => a.emailAddress.localeCompare(b.emailAddress));
  return {folder, people};
}

function ui_Inspect(folderId, email, permissionId) {
  const folder = FolderUtil.folder(folderId);
  const permission = personPermission_(folder.id, email, permissionId);
  return {folder, permission, origin: permissionPath_(folder, permission, email)};

}

function permissionPath_(folder, permission, email) {
  if (!permission) return null;
  const details = permission.permissionDetails || [];
  const inherited = details.filter(d => d.inherited === true);
  if (!inherited.length && details.some(d => d.inherited === false)) return null;

  const rolesAt = new Map();
  const unresolved = new Set();
  for (const d of inherited) {
    const role = d.role || permission.role;
    if (!d.inheritedFrom) {
      unresolved.add(role);
      continue;
    }
    const roles = rolesAt.get(d.inheritedFrom) || [];
    if (!roles.includes(role)) roles.push(role);
    rolesAt.set(d.inheritedFrom, roles);
  }
  if (!details.length) return {path: [{id: folder.id, name: folder.name}], incomplete: true, jumps: []};

  const node = f => ({id: f.id, name: f.name, roles: rolesAt.get(f.id) || []});
  const path = [node(folder)];
  const seen = new Set([folder.id]);
  const pending = new Set(rolesAt.keys());
  let child = folder;
  let incomplete = false;
  while (pending.size || unresolved.size) {
    const parentId = (child.parents || [])[0];
    if (!parentId || seen.has(parentId)) break;
    try {
      const parent = FolderUtil.folder(parentId);
      seen.add(parent.id);
      if (unresolved.size && child.inheritedPermissionsDisabled) {
        incomplete = true;
        unresolved.clear();
      }
      if (unresolved.size) {
        const p = personPermission_(parent.id, email, permission.id);
        if (p && p.view !== 'metadata') {
          const direct = (p.permissionDetails || []).filter(d => d.inherited === false);
          const roles = rolesAt.get(parent.id) || [];
          for (const d of direct) {
            if (unresolved.delete(d.role) && !roles.includes(d.role)) roles.push(d.role);
          }
          if (roles.length) rolesAt.set(parent.id, roles);
        }
        if (!p || p.view === 'metadata') {
          incomplete = incomplete || unresolved.size > 0;
          unresolved.clear();
        }
      }
      path.unshift(node(parent));
      pending.delete(parent.id);
      child = parent;
    } catch (error) {
      incomplete = true;
      break;
    }
  }
  const jumps = [];
  for (const id of pending) {
    try {
      jumps.push(node(FolderUtil.folder(id)));
    } catch (error) {
      incomplete = true;
    }
  }
  return {path, jumps, incomplete: incomplete || pending.size > 0 || unresolved.size > 0};
}

function ui_PersonChildren(folderId, email, permissionId, token) {
  const page = FolderUtil.children(folderId, token, true, 8);
  for (const folder of page.files) {
    try {
      folder.permission = personPermission_(folder.id, email, permissionId);
    } catch (error) {
      folder.error = error.message;
    }
  }
  return page;
}

function personPermission_(folderId, email, permissionId) {
  email = String(email).trim().toLowerCase();
  const matches = p => !p.deleted && p.type === 'user' &&
    String(p.emailAddress || '').toLowerCase() === email;
  if (permissionId) {
    try {
      const permission = Drive.Permissions.get(folderId, permissionId, {
        supportsAllDrives: true,
        fields: 'id,type,emailAddress,role,view,deleted,permissionDetails'
      });
      if (matches(permission)) return permission;
    } catch (error) {
      // Confirm absence by listing this folder. A failed read must surface.
    }
  }
  return FolderUtil.permissions(folderId).find(matches) || null;
}
