using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Administration;

/// <summary>Encapsulates content deployment event data.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ContentDeploymentEventArgs : EventArgs
{
	private ContentDeploymentJob job;

	/// <summary>Gets the current <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</summary>
	/// <returns>An object representing the current deployment job.</returns>
	public ContentDeploymentJob Job => job;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentEventArgs" /> object.</summary>
	/// <param name="job"></param>
	public ContentDeploymentEventArgs(ContentDeploymentJob job)
	{
		this.job = job;
	}
}
