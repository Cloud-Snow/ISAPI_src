using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a change to a view.</summary>
[ClientCallableType(Name = "ChangeView", ServerTypeId = "{865f3490-f526-4452-88e2-6e33357bae50}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPChangeView : SPChange
{
	/// <summary>Gets the GUID of the site in which the view that has changed.</summary>
	/// <returns>A GUID that identifies the view.</returns>
	[ClientCallable]
	public Guid WebId
	{
		[ClientCallableExceptionConstraint(FixedId = "a", ErrorType = typeof(NotSupportedException), Condition = "Thrown if the WebId in the SPChangeCollection's ChangeFields is null.")]
		get
		{
			return base.InternalWebId;
		}
	}

	/// <summary>Gets the GUID of the list to which the changed view applies.</summary>
	/// <returns>A GUID that identifies the list.</returns>
	[ClientCallable]
	public Guid ListId
	{
		[ClientCallableExceptionConstraint(FixedId = "a", ErrorType = typeof(NotSupportedException), Condition = "Thrown if the ListId in the SPChangeCollection's ChangeFields is null.")]
		get
		{
			return base.InternalListId;
		}
	}

	/// <summary>Gets the GUID of the view that has changed.</summary>
	/// <returns>A GUID that identifies the view.</returns>
	[ClientCallable(Name = "ViewId")]
	public Guid Id => (Guid)m_row[7];

	internal SPChangeView(SPChangeCollection changes, ArrayList rows, int rowIndex)
		: base(changes, rows, rowIndex)
	{
	}
}
