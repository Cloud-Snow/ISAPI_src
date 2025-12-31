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
public class SocialRestInternalServerErrorException : ClientServiceException
{
	protected SocialRestInternalServerErrorException(SerializationInfo si, StreamingContext context)
		: base(si, context)
	{
	}

	public SocialRestInternalServerErrorException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	public SocialRestInternalServerErrorException()
		: base(StringResourceManager.GetString(LocStringId.Social_RestException_InternalServerError))
	{
		base.ErrorInformation = new ErrorInformation
		{
			HttpStatusCode = HttpStatusCode.InternalServerError
		};
		base.ErrorInformation.ErrorTypeName = "SocialMicrofeedException";
	}

	public SocialRestInternalServerErrorException(string strMessage)
		: base(strMessage)
	{
		base.ErrorInformation = new ErrorInformation
		{
			HttpStatusCode = HttpStatusCode.InternalServerError
		};
		base.ErrorInformation.ErrorTypeName = "SocialMicrofeedException";
	}
}
