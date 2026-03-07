function ui_DeleteFiles(id, term) 
{
  try 
  {
    const util = new FolderUtil(id);
    util.DeleteFilesFromAllSubFolders(term, null, util.GetCurrentFolder());
    return " Succes! Files with the name '" + term + "' have been deleted succsesfully";
  } catch (e) 
  {
    throw new Error("Eșec la procesare: " + e.message);
  }
}

function ui_GetFolderData(rootId, folderName) {
  try {
    const util = new FolderUtil(rootId);
    const folder = util.SearchForSpecificFolder(folderName, util.GetCurrentFolder());
    
    if (!folder) return { error: "Folder not found." };

    return {
      id: folder.getId(),
      name: folder.getName(),
      access: util.GetAccessList(folderName) 
    };
  } catch (e) {
    return { error: e.message };
  }
}

function ui_ChangeUserRole(folderId, email, role) {
  const folder = DriveApp.getFolderById(folderId);
  const util = new FolderUtil();
  return util.ChangeUserRole(email, role, folder);
}

function ui_GetHierarchyData(rootId, folderName) {
  try {
    const util = new FolderUtil(rootId);
    const folder = folderName ? util.SearchForSpecificFolder(folderName) : util.GetCurrentFolder();
    
    if (!folder) return { error: "folder not found" };

    return {
      id: folder.getId(),
      name: folder.getName(),
      access: util.GetHierarchyAccessList(folder)
    };
  } catch (e) {
    return { error: e.message };
  }
}

function ui_ChangeHierarchyRole(folderId, email, role) {
  try {
    const folder = DriveApp.getFolderById(folderId);
    const util = new FolderUtil();
    util.ChangeHierarchyRole(email, role, folder);
    return "success role updated for folder and all subfolders";
  } catch (e) {
    return "error " + e.message;
  }
}

function ui_ChangeRole(folderId , email , role)
{
  try{
   const folder = DriveApp.getFolderById(folderId);
    const util = new FolderUtil();
    util.ChangeUserRole(email, role, folder);
    return " role updated for folder";
  }catch(e)
  {
    return "error" + e.message;
  }
}