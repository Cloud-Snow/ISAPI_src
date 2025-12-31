using System;
using System.Net;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Client;

[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SocialRestInvalidClientQueryException : ClientServiceException
{
	protected SocialRestInvalidClientQueryException(SerializationInfo si, StreamingContext context)
		: base(si, context)
	{
	}

	public SocialRestInvalidClientQueryException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	public SocialRestInvalidClientQueryException()
		: base(Resources.GetString("InvalidQueryExecution"))
	{
		base.ErrorInformation = new ErrorInformation
		{
			HttpStatusCode = HttpStatusCode.BadRequest
		};
	}

	public SocialRestInvalidClientQueryException(string strMessage)
		: base(strMessage)
	{
		base.ErrorInformation = new ErrorInformation
		{
			HttpStatusCode = HttpStatusCode.BadRequest
		};
	}
}
