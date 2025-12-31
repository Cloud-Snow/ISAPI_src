using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents an exception that is thrown when creating an object that has the same properties as another object.</summary>
[Serializable]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPDuplicateObjectException : ArgumentException
{
	internal SPDuplicateObjectException(SPPersistedObject obj)
		: this(SPResource.GetString("AdminObjectExists", obj.GetType().ToString(), obj.Name, obj.Parent.GetType(), obj.Parent.Name, obj.Id))
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPDuplicateObjectException" /> class.</summary>
	public SPDuplicateObjectException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPDuplicateObjectException" /> class based on the specified error string.</summary>
	/// <param name="error">A string containing the message that explains the reason for the exception.</param>
	public SPDuplicateObjectException(string error)
		: base(error)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPDuplicateObjectException" /> class based on the specified error string and exception.</summary>
	/// <param name="error">A string containing the message that explains the reason for the exception.</param>
	/// <param name="e">A System.Exception object that represents the cause of the exception.</param>
	public SPDuplicateObjectException(string error, Exception e)
		: base(error, e)
	{
	}
}
