using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class UpdatedConcurrencyException : ConcurrencyException
{
	internal UpdatedConcurrencyException(int state, Guid objectId)
		: this(state, objectId, null)
	{
	}

	internal UpdatedConcurrencyException(int state, Guid objectId, Exception innerException)
		: base("The object has been updated by another user since it was last fetched.", state, objectId, innerException)
	{
	}
}
