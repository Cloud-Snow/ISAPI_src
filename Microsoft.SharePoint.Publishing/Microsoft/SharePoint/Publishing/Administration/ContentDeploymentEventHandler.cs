using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Administration;

/// <summary>Handles the event raised when content is deployed.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public delegate void ContentDeploymentEventHandler(object sender, ContentDeploymentEventArgs e);
