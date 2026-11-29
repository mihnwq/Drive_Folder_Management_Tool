class FolderUtil {
  static get folderType() {
    return 'application/vnd.google-apps.folder';
  }

  static normalize(value) {
    return String(value || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toLowerCase()
      .replace(/[^\p{L}\p{N}]+/gu, ' ')
      .trim()
      .replace(/\s+/g, ' ');
  }

  static matches(name, term) {
    const a = this.normalize(name);
    const b = this.normalize(term);

    return !b ||
      a.includes(b) ||
      a.replace(/ /g, '').includes(b.replace(/ /g, ''));
  }

  static id(value) {
    const text = String(value || '').trim();
    const match =
      text.match(/\/folders\/([\w-]+)/) ||
      text.match(/[?&]id=([\w-]+)/);

    const id = match ? match[1] : text;

    if (!/^[\w-]+$/.test(id)) {
      throw new Error('Introdu un ID sau un link valid de folder.');
    }

    return id;
  }

  static file(id) {
    return Drive.Files.get(this.id(id), {
      supportsAllDrives: true,
      fields: 'id,name,mimeType,parents,inheritedPermissionsDisabled,trashed,webViewLink,capabilities(canShare,canTrash,canListChildren)'
    });
  }

  static folder(id) {
    const file = this.file(id);

    if (file.trashed || file.mimeType !== this.folderType) {
      throw new Error('ID-ul nu indica un folder activ.');
    }

    return file;
  }

  static children(id, token, foldersOnly, pageSize = 100) {
    const q =
      "'" + this.id(id) + "' in parents and trashed = false" +
      (foldersOnly ? " and mimeType = '" + this.folderType + "'" : '');

    const args = {
      q: q,
      pageSize,
      fields: 'nextPageToken,incompleteSearch,files(id,name,mimeType,webViewLink)',
      supportsAllDrives: true,
      includeItemsFromAllDrives: true
    };

    if (token) {
      args.pageToken = String(token);
    }

    const data = Drive.Files.list(args);

    if (data.incompleteSearch) {
      throw new Error('Drive a returnat o cautare incompleta. Reincearca scanarea.');
    }

    return {
      files: data.files || [],
      next: data.nextPageToken || ''
    };
  }

  static permissions(id) {
    const result = [];
    let token = '';

    do {
      const args = {
        supportsAllDrives: true,
        pageSize: 100,
        fields: 'nextPageToken,permissions(id,type,emailAddress,domain,role,deleted,view,expirationTime,permissionDetails)'
      };

      if (token) {
        args.pageToken = token;
      }

      const data = Drive.Permissions.list(this.id(id), args);

      result.push(
        ...(data.permissions || []).filter(p => !p.deleted)
      );

      token = data.nextPageToken || '';
    } while (token);

    return result;
  }

  static change(id, email, role) {
    const file = this.file(id);

    if (file.trashed) {
      throw new Error('Elementul este in cos.');
    }

    if (!file.capabilities || !file.capabilities.canShare) {
      throw new Error('Nu poti modifica partajarea acestui element.');
    }

    const permissions = this.permissions(id);

    const permission = permissions.find(p =>
      p.type === 'user' &&
      String(p.emailAddress || '').toLowerCase() === email
    );

    const before = permission ? permission.role : 'absent';

    if (
      permission &&
      ['owner', 'organizer', 'fileOrganizer'].includes(permission.role)
    ) {
      return {
        status: 'OMIS',
        before: before,
        message: 'Owner si rolurile administrative sunt protejate.'
      };
    }

    if (role === 'REMOVE' && !permission) {
      return {
        status: 'NIMIC',
        before: before,
        message: 'Nu exista o permisiune individuala pentru acest email.'
      };
    }

    const details = permission ? permission.permissionDetails || [] : [];
    const direct = details.find(d => d.inherited === false);
    const metadataOnly = permission && permission.view === 'metadata';
    const inherited = details.filter(d => d.inherited === true);
    const rank = {reader: 1, commenter: 2, writer: 3};
    if (permission && !metadataOnly && !direct && inherited.length &&
        (role === 'REMOVE' || rank[role] <= rank[permission.role])) {
      return {status: 'OMIS', before, message: 'Rolul este mostenit. Poti acorda un rol superior aici sau modifica permisiunea la sursa.'};
    }
    if (metadataOnly && role === 'REMOVE') {
      return {status: 'NIMIC', before, message: 'Contul vede doar numele folderului prin aceasta permisiune.'};
    }
    if (direct && direct.role === role && !metadataOnly) {
      return {status: 'NIMIC', before, message: 'Rolul direct este deja setat.'};
    }
    if (role === 'REMOVE') {
      Drive.Permissions.remove(id, permission.id, {
        supportsAllDrives: true
      });
    } else if (permission) {
      Drive.Permissions.update(
        { role: role },
        id,
        permission.id,
        { supportsAllDrives: true }
      );
    } else {
      Drive.Permissions.create(
        {
          type: 'user',
          emailAddress: email,
          role: role
        },
        id,
        {
          supportsAllDrives: true,
          sendNotificationEmail: false
        }
      );
    }

    const after = this.permissions(id).find(p =>
      p.type === 'user' &&
      String(p.emailAddress || '').toLowerCase() === email
    );

    const actual = after ? (after.view === 'metadata' ? 'doar metadate' : after.role) : 'absent';
    const expected = role === 'REMOVE' ? 'absent' : role;

    return {
      status: (actual === expected || (role === 'REMOVE' && after && (after.permissionDetails || []).length && after.permissionDetails.every(d => d.inherited === true))) ? 'OK' : 'VERIFICA',
      before: before,
      message:
        'Permisiune individuala dupa operatie: ' + actual +
        '. Accesul prin grup, domeniu sau link poate ramane.'
    };
  }
}