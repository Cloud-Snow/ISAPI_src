using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents an exception that is thrown when attempting to update an object that has been deleted.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPDeletedConcurrencyException : SPConcurrencyException
{
	internal SPDeletedConcurrencyException()
		: base(SPResource.GetString("DeletedConcurrencyException"))
	{
	}

	internal SPDeletedConcurrencyException(object obj)
		: base(SPResource.GetString("DeletedObjectConcurrencyException", obj))
	{
	}
}
