using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Represents the method that will handle the <see cref="E:Microsoft.SharePoint.Administration.SPFarm.ObjectsRestored" /> event of an <see cref="T:Microsoft.SharePoint.Administration.SPFarm" />. </summary>
/// <param name="sender">The object that raised the event. </param>
/// <param name="e">An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPRestoreEventArgs" /> object that contains the event data.</param>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public delegate void SPRestoreCompleteEventHandler(object sender, SPRestoreEventArgs e);
