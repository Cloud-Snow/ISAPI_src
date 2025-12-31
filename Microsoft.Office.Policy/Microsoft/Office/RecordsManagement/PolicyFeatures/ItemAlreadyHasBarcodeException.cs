using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.PolicyFeatures;

/// <summary>Represents an exception that occurs when an item already has a barcode.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ItemAlreadyHasBarcodeException : Exception
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.ItemAlreadyHasBarcodeException" /> class.</summary>
	public ItemAlreadyHasBarcodeException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.ItemAlreadyHasBarcodeException" /> class with a specified error message.</summary>
	/// <param name="message">The message that describes the error.</param>
	public ItemAlreadyHasBarcodeException(string message)
		: base(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionBarcodeAlreadySet, message))
	{
	}

	public ItemAlreadyHasBarcodeException(string message, Exception inner)
		: base(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionBarcodeAlreadySet, message), inner)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.ItemAlreadyHasBarcodeException" /> class with serialized data.</summary>
	/// <param name="si">The <see cref="T:System.Runtime.Serialization.SerializationInfo" /> object that holds the serialized object data about the exception being thrown.</param>
	/// <param name="sc">The <see cref="T:System.Runtime.Serialization.StreamingContext" /> object that contains contextual information about the source or destination.</param>
	public ItemAlreadyHasBarcodeException(SerializationInfo si, StreamingContext sc)
		: base(si, sc)
	{
	}
}
