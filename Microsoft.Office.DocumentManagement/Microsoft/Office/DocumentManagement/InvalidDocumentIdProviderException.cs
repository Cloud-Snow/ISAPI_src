using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.DocumentManagement;

/// <summary>Represents a message indicating that the system has determined that the <see cref="T:Microsoft.Office.DocumentManagement.lDocumentIdProvider" /> object is invalid.
/// </summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class InvalidDocumentIdProviderException : Exception
{
	/// <summary>Constructs a new instance of an <see cref="Microsoft.Office.DocumentManagement.InvalidDocumentIdProviderException" /> object.</summary>
	public InvalidDocumentIdProviderException()
	{
	}

	/// <summary>Constructs a new instance of an <see cref="T:Microsoft.Office.DocumentManagement.InvalidDocumentIdProviderException" /> object.</summary>
	/// <param name="message"></param>
	public InvalidDocumentIdProviderException(string message)
		: base(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocId_ProviderExceptionString, CultureInfo.CurrentUICulture) + message)
	{
	}

	/// <summary>Constructs a new instance of an <see cref="T:Microsoft.Office.DocumentManagement.InvalidDocumentIdProviderException" /> object.</summary>
	/// <param name="si"></param>
	/// <param name="sc"></param>
	protected InvalidDocumentIdProviderException(SerializationInfo si, StreamingContext sc)
		: base(si, sc)
	{
	}
}
