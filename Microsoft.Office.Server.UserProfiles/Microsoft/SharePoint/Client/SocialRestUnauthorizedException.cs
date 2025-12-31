using System;
using System.Net;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Client;

[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SocialRestUnauthorizedException : ClientServiceException
{
	protected SocialRestUnauthorizedException(SerializationInfo si, StreamingContext context)
		: base(si, context)
	{
	}

	public SocialRestUnauthorizedException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	public SocialRestUnauthorizedException()
		: base(StringResourceManager.GetString(LocStringId.Social_RestException_Unauthorized))
	{
		base.ErrorInformation = new ErrorInformation
		{
			HttpStatusCode = HttpStatusCode.Unauthorized
		};
		base.ErrorInformation.ErrorTypeName = "SocialMicrofeedException";
	}

	public SocialRestUnauthorizedException(string strMessage)
		: base(strMessage)
	{
		base.ErrorInformation = new ErrorInformation
		{
			HttpStatusCode = HttpStatusCode.Unauthorized
		};
		base.ErrorInformation.ErrorTypeName = "SocialMicrofeedException";
	}
}
