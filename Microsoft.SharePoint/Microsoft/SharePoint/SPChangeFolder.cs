using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a change to a folder.</summary>
[ClientCallableType(Name = "ChangeFolder", ServerTypeId = "{3b97573d-cee5-446a-853d-57ea0acf8aa4}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPChangeFolder : SPChange
{
	/// <summary>Gets the GUID of the site in which the folder changed.</summary>
	/// <returns>A GUID that identifies the site in which the folder has changed.</returns>
	[ClientCallable]
	public Guid WebId
	{
		[ClientCallableExceptionConstraint(FixedId = "a", ErrorType = typeof(NotSupportedException), Condition = "Thrown if the WebId in the SPChangeCollection's ChangeFields is null.")]
		get
		{
			return base.InternalWebId;
		}
	}

	/// <summary>Gets the GUID of the folder that has changed.</summary>
	/// <returns>A GUID that identifies the folder that has changed.</returns>
	[ClientCallable]
	public Guid UniqueId
	{
		[ClientCallableExceptionConstraint(FixedId = "a", ErrorType = typeof(NotSupportedException), Condition = "Thrown if the DocId in the SPChangeCollection's ChangeFields is null.")]
		get
		{
			return base.InternalUniqueId;
		}
	}

	public Guid ListId => base.InternalListId;

	internal string ServerRelativeUrl => "/" + base.InternalUrl;

	internal SPChangeFolder(SPChangeCollection changes, ArrayList rows, int rowIndex)
		: base(changes, rows, rowIndex)
	{
	}
}
