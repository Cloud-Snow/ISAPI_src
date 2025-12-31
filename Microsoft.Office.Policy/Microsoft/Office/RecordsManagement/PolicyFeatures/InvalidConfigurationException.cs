using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.PolicyFeatures;

/// <summary>Represents an exception that occurs when the configuration is invalid.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class InvalidConfigurationException : Exception
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.InvalidConfigurationException" /> class.</summary>
	public InvalidConfigurationException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.InvalidConfigurationException" /> class with a specified error message.</summary>
	/// <param name="message">The message that describes the error.</param>
	public InvalidConfigurationException(string message)
		: base(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionInvalidConfig, message))
	{
	}

	public InvalidConfigurationException(string message, Exception inner)
		: base(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionInvalidConfig, message), inner)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.InvalidConfigurationException" /> class with serialized data.</summary>
	/// <param name="si">The <see cref="T:System.Runtime.Serialization.SerializationInfo" /> object that holds the serialized object data about the exception being thrown.</param>
	/// <param name="sc">The <see cref="T:System.Runtime.Serialization.StreamingContext" /> object that contains contextual information about the source or destination of the serialized object data stream.</param>
	public InvalidConfigurationException(SerializationInfo si, StreamingContext sc)
		: base(si, sc)
	{
	}
}
