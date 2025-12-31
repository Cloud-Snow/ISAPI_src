using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class SocialDataStoreException : SPException
{
	protected SocialDataStoreException(SerializationInfo serializationInfo, StreamingContext streamingContext)
		: base(serializationInfo, streamingContext)
	{
	}

	public SocialDataStoreException(SocialDataStoreExceptionCode error, string errorMessage)
		: base(Enum.GetName(typeof(SocialDataStoreExceptionCode), error) + " : " + errorMessage, (int)error)
	{
	}
}
