using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.PolicyFeatures;

/// <summary>Represents an exception for an invalid barcode generator.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class InvalidBarcodeGeneratorException : Exception
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.InvalidBarcodeGeneratorException" /> class.</summary>
	public InvalidBarcodeGeneratorException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.InvalidBarcodeGeneratorException" /> class with a specified error message.</summary>
	/// <param name="message">The message that describes the error.</param>
	public InvalidBarcodeGeneratorException(string message)
		: base(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionInvalidBarcodeGenerator, message))
	{
	}

	public InvalidBarcodeGeneratorException(string message, Exception inner)
		: base(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionInvalidBarcodeGenerator, message), inner)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.InvalidBarcodeGeneratorException" /> class with serialized data.</summary>
	/// <param name="si">The <see cref="T:System.Runtime.Serialization.SerializationInfo" /> that holds the serialized object data about the exception being thrown.</param>
	/// <param name="sc">The <see cref="T:System.Runtime.Serialization.StreamingContext" /> that contains contextual information about the source or destination.</param>
	public InvalidBarcodeGeneratorException(SerializationInfo si, StreamingContext sc)
		: base(si, sc)
	{
	}
}
