using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a change to a site column.</summary>
[ClientCallableType(Name = "ChangeField", ServerTypeId = "{8d687151-6601-4ad0-9e94-91448e3e2749}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPChangeField : SPChange
{
	/// <summary>Gets the GUID of the site in which the site column has changed.</summary>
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

	/// <summary>Gets the GUID that identifies the site column that changed.</summary>
	/// <returns>A GUID that identifies the site column.</returns>
	[ClientCallable(Name = "FieldId")]
	public Guid Id
	{
		[ClientCallableExceptionConstraint(FixedId = "a", ErrorType = typeof(NotSupportedException), Condition = "Thrown if the ContentTypeId in the SPChangeCollection's ChangeFields is null.")]
		get
		{
			object obj = m_row[9];
			if (obj is DBNull)
			{
				throw new NotSupportedException();
			}
			return new Guid((byte[])obj);
		}
	}

	internal Guid ListId => base.InternalListId;

	internal SPChangeField(SPChangeCollection changes, ArrayList rows, int rowIndex)
		: base(changes, rows, rowIndex)
	{
	}
}
