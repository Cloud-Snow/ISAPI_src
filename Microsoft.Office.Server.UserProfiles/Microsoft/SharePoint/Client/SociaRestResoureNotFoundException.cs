using System;
using System.Net;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Client;

[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SociaRestResoureNotFoundException : ClientServiceException
{
	protected SociaRestResoureNotFoundException(SerializationInfo si, StreamingContext context)
		: base(si, context)
	{
	}

	public SociaRestResoureNotFoundException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	public SociaRestResoureNotFoundException()
		: base(Resources.GetString("InvalidQueryExecution"))
	{
		base.ErrorInformation = new ErrorInformation
		{
			HttpStatusCode = HttpStatusCode.BadRequest
		};
	}

	public SociaRestResoureNotFoundException(string strMessage)
		: base(strMessage)
	{
		base.ErrorInformation = new ErrorInformation
		{
			HttpStatusCode = HttpStatusCode.BadRequest
		};
	}
}
