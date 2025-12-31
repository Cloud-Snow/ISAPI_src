using System;
using System.Net;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Client;

[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SociaRestUserNotFoundException : ClientServiceException
{
	protected SociaRestUserNotFoundException(SerializationInfo si, StreamingContext context)
		: base(si, context)
	{
	}

	public SociaRestUserNotFoundException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	public SociaRestUserNotFoundException()
		: base(Resources.GetString("InvalidQueryExecution"))
	{
		base.ErrorInformation = new ErrorInformation
		{
			HttpStatusCode = HttpStatusCode.NotFound
		};
	}

	public SociaRestUserNotFoundException(string strMessage)
		: base(strMessage)
	{
		base.ErrorInformation = new ErrorInformation
		{
			HttpStatusCode = HttpStatusCode.NotFound
		};
	}
}
