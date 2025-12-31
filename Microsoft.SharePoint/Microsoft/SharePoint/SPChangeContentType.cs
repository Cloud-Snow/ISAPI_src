using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a change to a content type.</summary>
[ClientCallableType(Name = "ChangeContentType", ServerTypeId = "{b50ef7a3-7f78-4afc-91ef-616591de9e4d}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPChangeContentType : SPChange
{
	/// <summary>Gets the GUID of the site in which the content type has changed.</summary>
	/// <returns>A GUID that identifies the site in which the content type has changed.</returns>
	[ClientCallable]
	public Guid WebId
	{
		[ClientCallableExceptionConstraint(FixedId = "a", ErrorType = typeof(NotSupportedException), Condition = "Thrown if the WebId in the SPChangeCollection's ChangeFields is null.")]
		get
		{
			return base.InternalWebId;
		}
	}

	/// <summary>Gets the GUID that identifies the content type that has changed.</summary>
	/// <returns>A GUID that identifies the content type that has changed.</returns>
	[ClientCallableProperty(Name = "ContentTypeId")]
	public SPContentTypeId Id => new SPContentTypeId((byte[])m_row[9]);

	internal Guid ListId => base.InternalListId;

	internal SPChangeContentType(SPChangeCollection changes, ArrayList rows, int rowIndex)
		: base(changes, rows, rowIndex)
	{
	}
}
