class FolderUtil {
  static get folderType() {
    return 'application/vnd.google-apps.folder';
  }

  static get permissionFields() {
    return 'id,type,emailAddress,domain,role,view,deleted,expirationTime,permissionDetails';
  }

  static id(value) {
    const text = String(value || '').trim();
    const match = text.match(/\/folders\/([\w-]+)/) ||
      text.match(/[?&]id=([\w-]+)/);
    const id = match ? match[1] : text;

    if (!/^[\w-]+$/.test(id)) {
      throw new Error('Introdu un ID sau un link valid.');
    }

    return id;
  }

  static file(value) {
    return Drive.Files.get(this.id(value), {
      supportsAllDrives: true,
      fields: 'id,name,mimeType,trashed,capabilities(canTrash)'
    });
  }

  static folder(value) {
    const file = this.file(value);

    if (file.trashed || file.mimeType !== this.folderType) {
      throw new Error('Linkul trebuie sa indice un folder activ.');
    }

    return file;
  }

  static children(id, token) {
    const args = {
      q: "'" + this.id(id) + "' in parents and trashed = false",
      pageSize: 100,
      fields: 'nextPageToken,incompleteSearch,files(id,name,mimeType)',
      supportsAllDrives: true,
      includeItemsFromAllDrives: true
    };

    if (token) args.pageToken = String(token);

    const data = Drive.Files.list(args);

    return {
      files: data.files || [],
      next: data.nextPageToken || '',
      incomplete: Boolean(data.incompleteSearch)
    };
  }

  static permissions(id) {
    id = this.id(id);
    const result = [];
    let token = '';

    do {
      const args = {
        supportsAllDrives: true,
        pageSize: 100,
        fields: 'nextPageToken,permissions(' + this.permissionFields + ')'
      };

      if (token) args.pageToken = token;

      const data = Drive.Permissions.list(id, args);
      result.push(...(data.permissions || []).filter(p => !p.deleted));
      token = data.nextPageToken || '';
    } while (token);

    return result;
  }

  static change(id, permissionId, email, role) {
    const permission = Drive.Permissions.get(id, permissionId, {
      supportsAllDrives: true,
      fields: this.permissionFields
    });

    const address = String(permission.emailAddress || '').trim().toLowerCase();
    const before = permission.role || '';
    const details = permission.permissionDetails || [];
    const protectedRoles = ['owner', 'organizer', 'fileOrganizer'];
    const inheritedOnly = details.some(d => d.inherited === true) &&
      !details.some(d => d.inherited === false);

    if (permission.deleted || permission.type !== 'user' || address !== email) {
      return {
        status: 'OMIS',
        before,
        message: 'Permisiunea curenta nu corespunde contului din scanare.'
      };
    }

    if (protectedRoles.includes(before) || details.some(d => protectedRoles.includes(d.role))) {
      return {
        status: 'OMIS',
        before,
        message: 'Rol administrativ protejat.',
        permission
      };
    }

    if (permission.view === 'metadata' || inheritedOnly) {
      return {
        status: 'OMIS',
        before,
        message: 'Permisiune mostenita sau limitata la metadate.',
        permission
      };
    }

    if (role === 'REMOVE') {
      Drive.Permissions.remove(id, permissionId, { supportsAllDrives: true });

      return {
        status: 'OK',
        before,
        message: 'Permisiunea vizata a fost eliminata.'
      };
    }

    const updated = Drive.Permissions.update(
      { role },
      id,
      permissionId,
      { supportsAllDrives: true, fields: this.permissionFields }
    );

    return {
      status: 'OK',
      before,
      message: 'Permisiunea a fost actualizata.',
      permission: Object.assign({}, permission, updated)
    };
  }

  static trash(id, term) {
    const file = this.file(id);

    if (file.mimeType === this.folderType || !file.name.includes(term)) {
      throw new Error('Fisierul nu mai corespunde cautarii.');
    }

    if (file.trashed) {
      return { status: 'NIMIC', before: 'in cos', message: 'Fisierul este deja in cos.' };
    }

    if (!file.capabilities || !file.capabilities.canTrash) {
      throw new Error('Nu poti muta acest fisier in cos.');
    }

    Drive.Files.update(
      { trashed: true },
      id,
      null,
      { supportsAllDrives: true, fields: 'id,trashed' }
    );

    return { status: 'OK', before: 'activ', message: 'Fisier mutat in cos.' };
  }
}