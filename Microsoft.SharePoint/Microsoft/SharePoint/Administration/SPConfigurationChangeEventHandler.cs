using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Provides an event handler for when an object changes.</summary>
/// <param name="sender">An object that represents the object that changed.</param>
/// <param name="e">An <see cref="T:Microsoft.SharePoint.Administration.SPConfigurationChangeEventArgs" /> object that provides data about the object changes to the event handler.</param>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public delegate void SPConfigurationChangeEventHandler(object sender, SPConfigurationChangeEventArgs e);
