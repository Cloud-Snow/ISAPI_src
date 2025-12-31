using System;
using System.Net;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Client;

[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SocialRestServerObjectNullReferenceException : ClientServiceException
{
	protected SocialRestServerObjectNullReferenceException(SerializationInfo si, StreamingContext context)
		: base(si, context)
	{
	}

	public SocialRestServerObjectNullReferenceException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	public SocialRestServerObjectNullReferenceException()
		: base(Resources.GetString("ServerObjectIsNull"))
	{
		base.ErrorInformation = new ErrorInformation
		{
			HttpStatusCode = HttpStatusCode.MethodNotAllowed
		};
		base.ErrorInformation.ErrorTypeName = "SocialMicrofeedException";
	}

	public SocialRestServerObjectNullReferenceException(string strMessage)
		: base(strMessage)
	{
		base.ErrorInformation = new ErrorInformation
		{
			HttpStatusCode = HttpStatusCode.MethodNotAllowed
		};
	}
}
