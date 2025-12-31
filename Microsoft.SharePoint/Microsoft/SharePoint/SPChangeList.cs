using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a change to a list.</summary>
[ClientCallableType(Name = "ChangeList", ServerTypeId = "{d3ef3368-ff71-4de1-867c-19693c781587}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPChangeList : SPChange
{
	internal Guid RootFolderId => base.InternalUniqueId;

	/// <summary>Gets the GUID of the site containing the list that has changed.</summary>
	/// <returns>A GUID that identifies the list that has changed.</returns>
	[ClientCallable]
	public Guid WebId
	{
		[ClientCallableExceptionConstraint(FixedId = "a", ErrorType = typeof(NotSupportedException), Condition = "Thrown if the WebId in the SPChangeCollection's ChangeFields is null.")]
		get
		{
			return base.InternalWebId;
		}
	}

	/// <summary>Gets the GUID of the list that has changed.</summary>
	/// <returns>A GUID that identifies the list that has changed.</returns>
	[ClientCallable(Name = "ListId")]
	public Guid Id
	{
		[ClientCallableExceptionConstraint(FixedId = "a", ErrorType = typeof(NotSupportedException), Condition = "Thrown if the ListId in the SPChangeCollection's ChangeFields is null.")]
		get
		{
			return base.InternalListId;
		}
	}

	public SPContentTypeId ContentTypeId => new SPContentTypeId((byte[])m_row[9]);

	internal SPChangeList(SPChangeCollection changes, ArrayList rows, int rowIndex)
		: base(changes, rows, rowIndex)
	{
	}
}
