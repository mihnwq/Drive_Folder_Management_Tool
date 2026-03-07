class FolderUtil
{

//Specify the root folder.
  constructor(id = null)
  {
     this.currentFolder = null;

    if(id !== null)
    {

      try 
      {
        this.currentFolder = DriveApp.getFolderById(id);
      } catch (e) 
      {
        console.error("ID_Invalid" + e.message);
      }

    } 
  }

  GetCurrentFolder()
  {
    return this.currentFolder;
  }

  FindFilesBySubstring(substring, targetFolder = null) 
  {
 
  if (!targetFolder ) return ;

  const safeSubstring = substring.replace(/'/g, "\\'");

  const query = "title contains '" + safeSubstring + "' and trashed = false";

  return targetFolder.searchFiles(query);
 }

  GetSubFolders(targetFolder = null) 
  {
   if(!targetFolder) return;
  
  return targetFolder.getFolders();
  }

  FindSubFolder(name , targetFolder = null) 
  {
    if(!targetFolder) return;
     
  const iter = this.currentFolder.getFoldersByName(name);
  return iter.hasNext() ? iter.next() : null;
  }

   FindFoldersBySubstring(substring) 
   {
   if (!this.currentFolder) return;

 
  
   const safeSubstring = substring.replace(/'/g, "\\'");

   

   const query = "title contains '" + safeSubstring + "' and mimeType = 'application/vnd.google-apps.folder' and trashed = false";
   return this.currentFolder.searchFolders(query);
   }
 
  
  
 CreateSubFolder(name) 
 {
    
    if (this.currentFolder !== null) 
    {
      return this.currentFolder.createFolder(name);
    } else 
    {  
      this.currentFolder = DriveApp.createFolder(name);
      return this.currentFolder;
    }
 }



  CreateSpecifciFile(name, content, type = MimeType.PLAIN_TEXT, targetFolder = null)
  {
    if (!targetFolder) return null;
  
   return targetFolder.createFile(name, content, type);

  }

  DeleteFiles(name = null, type = null, targetFolder = null)
  {
    if((!name && !type) || !targetFolder) return;

    const files = targetFolder.getFiles();

    while(files.hasNext())
    {
      const file = files.next();

      const nameMatches = name ? file.getName().includes(name) : true;

      const typeMatches = type ? file.getMimeType() === type : true;

     if (nameMatches && typeMatches)
    {
      file.setTrashed(true);
    }

    }

  }

  DeleteFilesFromAllSubFolders(name = null, type = null , targetFolder = null)
  {
    if(!targetFolder) return;

    this.DeleteFiles(name,type,targetFolder);

    const subFolders = this.GetSubFolders(targetFolder);

    while(subFolders.hasNext())
    {
       this.DeleteFilesFromAllSubFolders(name,type,subFolders.next());
    }
  }

 

   SearchForSpecificFolder(name = null) {
  if (!name) return null
  
  const query = `name contains '${name}' and mimeType = 'application/vnd.google-apps.folder' and trashed = false`
  
  try {
    const folders = Drive.Files.list({
      q: query,
      fields: "files(id, name)",
      includeItemsFromAllDrives: true,
      supportsAllDrives: true
    })

    if (folders.files && folders.files.length > 0) {
      return DriveApp.getFolderById(folders.files[0].id)
    }
  } catch (e) {
    console.log("eroare " + e.message)
  }
  return null
}


  SelfDestruct(targetFolder = null)
  {
    if(!targetFolder) return;

    targetFolder.setTrashed(true);
  }

  ///PERMISSIONS SPECIFIC FIELDS:



GetAccessList(name = null, targetFolder = null) {
  if (!name && !targetFolder) return []

  let folder = targetFolder || this.SearchForSpecificFolder(name)
  if (!folder) return []

  const folderId = folder.getId()
  const accessList = []

  try {
    
    const response = Drive.Permissions.list(folderId, {
      fields: "permissions(emailAddress, role, id, type)",
      supportsAllDrives: true 
    })

    response.permissions.forEach(perm => {
      if (perm.type === "user" || perm.type === "group") {
        accessList.push({
          email: perm.emailAddress,
          role: perm.role.toUpperCase(),
          id: perm.id 
        })
      }
    })
  } catch (e) {
    console.log("eroare la citit permisiuni " + e.message)
  }

  return accessList
}

ChangeUserRole(email, newRole, targetFolder = null) {
  const folder = targetFolder
  if (!folder) return "nu am primit folder"
  
  const folderId = folder.getId()
  const userEmail = email.toLowerCase()

 
  const roleMap = { 'EDITOR': 'writer', 'VIEWER': 'reader' }
  const apiRole = roleMap[newRole] || newRole.toLowerCase()

  try {
    const currentList = Drive.Permissions.list(folderId, {
      fields: "permissions(id, emailAddress, role)",
      supportsAllDrives: true 
    })

    const existingPerm = currentList.permissions.find(p => 
      p.emailAddress && p.emailAddress.toLowerCase() === userEmail
    )

    if (newRole === "REMOVE") {
      if (existingPerm) {
       
        Drive.Permissions.remove(folderId, existingPerm.id, { supportsAllDrives: true })
        return `acces eliminat pentru ${email}`
      }
      return `${email} nu are acces`
    }

    if (existingPerm) {
      
      Drive.Permissions.update({ role: apiRole }, folderId, existingPerm.id, {
        supportsAllDrives: true 
      })
    } else {
      Drive.Permissions.create({
        role: apiRole,
        type: "user",
        emailAddress: userEmail
      }, folderId, {
        sendNotificationEmail: false,
        supportsAllDrives: true 
      })
    }

    return `utilizatorul ${email} este acum ${newRole}`
  } catch (e) {
    return "eroare la schimbare rol " + e.message
  }
}

ChangeHierarchyRole(email, newRole, targetFolder = null) {
  const folder = targetFolder
  if (!folder) return

  const folderId = folder.getId()
  
  
  this.ChangeUserRole(email, newRole, folder)

  
  const query = `'${folderId}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false`
  try {
    const children = Drive.Files.list({
      q: query,
      fields: "files(id, name)",
      includeItemsFromAllDrives: true, 
      supportsAllDrives: true 
    })

    if (children.files && children.files.length > 0) {
      children.files.forEach(child => {
      
        const childFolder = DriveApp.getFolderById(child.id)
        this.ChangeHierarchyRole(email, newRole, childFolder)
      })
    }
  } catch (e) {
    console.log("eroare in ierare " + e.message)
  }
}


GetHierarchyAccessList(targetFolder = null) {
  const folder = targetFolder
  if (!folder) return []

  const folderId = folder.getId()
  const folderName = folder.getName()
  let results = []

  const currentPermissions = this.GetAccessList(null, folder)
  results = currentPermissions.map(p => ({
    folder: folderName,
    email: p.email,
    role: p.role
  }))
  const query = `'${folderId}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false`
  
  try {
    const children = Drive.Files.list({
      q: query,
      fields: "files(id, name)",
      includeItemsFromAllDrives: true, 
      supportsAllDrives: true 
    })

    if (children.files && children.files.length > 0) {
      children.files.forEach(child => {
        
        const childFolder = DriveApp.getFolderById(child.id)
        results = results.concat(this.GetHierarchyAccessList(childFolder))
      })
    }
  } catch (e) {
    
    console.log("eroare scanare subfolder " + folderName + " " + e.message)
  }

  return results
}


}
  


