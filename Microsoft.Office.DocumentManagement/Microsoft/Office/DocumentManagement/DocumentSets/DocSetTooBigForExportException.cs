using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.DocumentManagement.DocumentSets;

/// <summary>Specifies the exception thrown during a Send To Other Location or Export Document Set function when the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets" /> object exceeds 50 megabytes (MB).</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class DocSetTooBigForExportException : Exception
{
	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocSetTooBigForExportException" /> object.</summary>
	public DocSetTooBigForExportException()
	{
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocSetTooBigForExportException" /> object.</summary>
	/// <param name="message">A message containing information about the exception.</param>
	public DocSetTooBigForExportException(string message)
		: base(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetException_Export_TooBig, CultureInfo.CurrentUICulture) + message)
	{
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocSetTooBigForExportException" /> object with serialized data.</summary>
	/// <param name="si">The serialized object data about the exception being thrown.</param>
	/// <param name="sc">The contextual information about the source or destination.</param>
	protected DocSetTooBigForExportException(SerializationInfo si, StreamingContext sc)
		: base(si, sc)
	{
	}
}
