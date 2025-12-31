using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.PolicyFeatures;

/// <summary>Represents an exception that occurs when a policy feature is not enabled.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PolicyFeatureNotEnabledException : Exception
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.PolicyFeatureNotEnabledException" /> class.</summary>
	public PolicyFeatureNotEnabledException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.PolicyFeatureNotEnabledException" /> class with a specified error message.</summary>
	/// <param name="message">The message that describes the error.</param>
	public PolicyFeatureNotEnabledException(string message)
		: base(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionPolicyFeatureNA, message))
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.PolicyFeatures.PolicyFeatureNotEnabledException" /> class with serialized data.</summary>
	/// <param name="si">The <see cref="T:System.Runtime.Serialization.SerializationInfo" /> object that holds the serialized object data about the exception being thrown.</param>
	/// <param name="sc">The <see cref="T:System.Runtime.Serialization.StreamingContext" /> object that contains contextual information about the source or destination of the serialized object data stream.</param>
	public PolicyFeatureNotEnabledException(SerializationInfo si, StreamingContext sc)
		: base(si, sc)
	{
	}
}
