using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a change to an alert.</summary>
[ClientCallableType(Name = "ChangeAlert", ServerTypeId = "{04f51ef5-013c-4e05-b23f-a9719e69a49a}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPChangeAlert : SPChange
{
	/// <summary>Gets the GUID of the site in which the alert changed.</summary>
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

	/// <summary>Gets the GUID that identifies the alert that changed.</summary>
	/// <returns>A GUID that identifies the alert.</returns>
	[ClientCallable(Name = "AlertId")]
	public Guid Id => (Guid)m_row[7];

	public Guid ListId => base.InternalListId;

	internal SPChangeAlert(SPChangeCollection changes, ArrayList rows, int rowIndex)
		: base(changes, rows, rowIndex)
	{
	}
}
