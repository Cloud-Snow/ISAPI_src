using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.PolicyFeatures;

/// <summary>Represents an exception for an invalid barcode value.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class InvalidBarcodeValueException : Exception
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.InvalidBarcodeValueException" /> class.</summary>
	public InvalidBarcodeValueException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.InvalidBarcodeValueException" /> class with a specified error message.</summary>
	/// <param name="message">The message that describes the error.</param>
	public InvalidBarcodeValueException(string message)
		: base(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionInvalidBarcodeValue, message))
	{
	}

	public InvalidBarcodeValueException(string message, Exception inner)
		: base(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionInvalidBarcodeValue, message), inner)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.InvalidBarcodeValueException" /> class with serialized data.</summary>
	/// <param name="si">The <see cref="T:System.Runtime.Serialization.SerializationInfo" /> object that holds the serialized object data about the exception being thrown.</param>
	/// <param name="sc">The <see cref="T:System.Runtime.Serialization.StreamingContext" /> object that contains contextual information about the source or destination.</param>
	public InvalidBarcodeValueException(SerializationInfo si, StreamingContext sc)
		: base(si, sc)
	{
	}
}
