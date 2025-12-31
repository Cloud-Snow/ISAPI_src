using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents an en exception that occurs while performing an operation on a distribution list for a group.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPDistributionGroupException : SPException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPDistributionGroupException" /> class.</summary>
	public SPDistributionGroupException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPDistributionGroupException" /> class based on the specified error message.</summary>
	/// <param name="message">A string that contains the error message that explains the reason for the exception.</param>
	public SPDistributionGroupException(string message)
		: base(message)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPDistributionGroupException" /> class based on the specified error message and exception object.</summary>
	/// <param name="message">A string that contains the error message that explains the reason for the exception.</param>
	/// <param name="innerException">A System.Exception object that represents the cause of the current exception.  </param>
	public SPDistributionGroupException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPDistributionGroupException" /> class based on the specified serialization data and stream context.</summary>
	/// <param name="si">A System.Runtime.Serialization.SerializationInfo object that stores data for serialization or deserialization.</param>
	/// <param name="context">A System.Runtime.Serialization.StreamingContext structure that describes the source and destination of a serialized stream.    </param>
	protected SPDistributionGroupException(SerializationInfo si, StreamingContext context)
		: base(si, context)
	{
	}
}
