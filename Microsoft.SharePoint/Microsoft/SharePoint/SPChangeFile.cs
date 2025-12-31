using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a change to a file that is outside a list or to an attachment.</summary>
[ClientCallableType(Name = "ChangeFile", ServerTypeId = "{59dd36eb-9235-4dad-a8fd-26d3c11a6a18}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPChangeFile : SPChange
{
	/// <summary>Gets the GUID of the site in which the file changed.</summary>
	/// <returns>A GUID that identifies the site.</returns>
	[ClientCallable]
	public Guid WebId
	{
		[ClientCallableExceptionConstraint(FixedId = "a", ErrorType = typeof(NotSupportedException), Condition = "Thrown if the WebId in the SPChangeCollection's ChangeFields is null.")]
		get
		{
			return base.InternalWebId;
		}
	}

	/// <summary>Gets the GUID that identifies the file that changed.</summary>
	/// <returns>A GUID that identifies the file.</returns>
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

	internal SPChangeFile(SPChangeCollection changes, ArrayList rows, int rowIndex)
		: base(changes, rows, rowIndex)
	{
	}
}
