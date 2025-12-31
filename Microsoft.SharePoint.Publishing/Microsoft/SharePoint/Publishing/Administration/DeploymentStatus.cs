using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Administration;

/// <summary>Indicates the incremental deployment status for a single object.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class DeploymentStatus
{
	private SPDeploymentObjectType objectType = SPDeploymentObjectType.Web;

	private string objectUrl;

	private Guid objectId = Guid.Empty;

	private string exportChangeToken;

	private SPIncludeDescendants includeDescendants = SPIncludeDescendants.All;

	/// <summary>Gets or sets the object type.</summary>
	public SPDeploymentObjectType ObjectType
	{
		get
		{
			return objectType;
		}
		set
		{
			objectType = value;
		}
	}

	/// <summary>Gets or sets the object URL.</summary>
	public string Url
	{
		get
		{
			return objectUrl;
		}
		set
		{
			objectUrl = value;
		}
	}

	/// <summary>Gets or sets the object identifier (ID).</summary>
	public Guid Id
	{
		get
		{
			return objectId;
		}
		set
		{
			objectId = value;
		}
	}

	/// <summary>Gets or sets the last successful export change token of the object.</summary>
	public string LastExportChangeToken
	{
		get
		{
			return exportChangeToken;
		}
		set
		{
			exportChangeToken = value;
		}
	}

	/// <summary>Gets or sets whether the descendents for this object were included in the earlier export.</summary>
	public SPIncludeDescendants IncludeDescendants
	{
		get
		{
			return includeDescendants;
		}
		set
		{
			includeDescendants = value;
		}
	}

	/// <summary>Creates a new instance of a <see cref="T:Microsoft.SharePoint.Publishing.Administration.DeploymentStatus" /> object.</summary>
	public DeploymentStatus()
	{
	}
}
