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
    const permissions = [];
    let token = '';

    do {
      const args = {
        supportsAllDrives: true,
        pageSize: 100,
        fields: 'nextPageToken,permissions(' + this.permissionFields + ')'
      };

      if (token) args.pageToken = token;

      const data = Drive.Permissions.list(id, args);
      permissions.push(...(data.permissions || []).filter(p => !p.deleted));
      token = data.nextPageToken || '';
    } while (token);

    return permissions;
  }

  static permission(id, permissionId) {
    return Drive.Permissions.get(id, permissionId, {
      supportsAllDrives: true,
      fields: this.permissionFields
    });
  }

  static source(permission) {
    const details = permission.permissionDetails || [];

    if (details.some(d => d.inherited === false)) {
      return details.some(d => d.inherited === true)
        ? 'DIRECT_SI_MOSTENIT'
        : 'DIRECT';
    }

    return details.some(d => d.inherited === true)
      ? 'MOSTENIT'
      : 'NEPRECIZAT';
  }

  static change(id, permissionId, email, role) {
    const permission = this.permission(id, permissionId);
    const address = String(permission.emailAddress || '').toLowerCase();
    const before = permission.role || '';

    if (permission.deleted || permission.type !== 'user' || address !== email) {
      return {
        status: 'OMIS',
        before,
        message: 'Permisiunea curenta nu corespunde contului din scanare.',
        permission: null
      };
    }

    if (
      ['owner', 'organizer', 'fileOrganizer'].includes(before) ||
      (permission.permissionDetails || []).some(d =>
        ['owner', 'organizer', 'fileOrganizer'].includes(d.role)
      )
    ) {
      return {
        status: 'OMIS',
        before,
        message: 'Rol administrativ protejat.',
        permission
      };
    }

    if (permission.view === 'metadata' || this.source(permission) === 'MOSTENIT') {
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
        message: 'Drive a confirmat eliminarea permisiunii vizate.'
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
      message: 'Drive a confirmat actualizarea permisiunii.',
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