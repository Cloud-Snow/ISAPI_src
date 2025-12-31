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
public class SocialRestMethodNotAllowedException : ClientServiceException
{
	protected SocialRestMethodNotAllowedException(SerializationInfo si, StreamingContext context)
		: base(si, context)
	{
	}

	public SocialRestMethodNotAllowedException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	public SocialRestMethodNotAllowedException()
		: base(StringResourceManager.GetString(LocStringId.Social_RestException_MethodNotAllowed))
	{
		base.ErrorInformation = new ErrorInformation
		{
			HttpStatusCode = HttpStatusCode.MethodNotAllowed
		};
		base.ErrorInformation.ErrorTypeName = "SocialMicrofeedException";
	}

	public SocialRestMethodNotAllowedException(string strMessage)
		: base(strMessage)
	{
		base.ErrorInformation = new ErrorInformation
		{
			HttpStatusCode = HttpStatusCode.MethodNotAllowed
		};
	}
}
