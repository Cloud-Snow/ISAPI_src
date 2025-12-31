using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.PolicyFeatures;

/// <summary>Represents an exception that occurs when a policy resource is not enabled.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PolicyResourceNotEnabledException : Exception
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.PolicyResourceNotEnabledException" /> class.</summary>
	public PolicyResourceNotEnabledException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.PolicyResourceNotEnabledException" /> class with a specified error message.</summary>
	/// <param name="message">The message that describes the error.</param>
	public PolicyResourceNotEnabledException(string message)
		: base(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionPolicyResourceNA, message))
	{
	}

	public PolicyResourceNotEnabledException(string message, Exception inner)
		: base(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionPolicyResourceNA, message), inner)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.PolicyResourceNotEnabledException" /> class with serialized data.</summary>
	/// <param name="si">The <see cref="T:System.Runtime.Serialization.SerializationInfo" /> object that holds the serialized object data about the exception being thrown.</param>
	/// <param name="sc">The <see cref="T:System.Runtime.Serialization.StreamingContext" /> object that contains contextual information about the source or destination of the serialized object data stream.</param>
	public PolicyResourceNotEnabledException(SerializationInfo si, StreamingContext sc)
		: base(si, sc)
	{
	}
}
