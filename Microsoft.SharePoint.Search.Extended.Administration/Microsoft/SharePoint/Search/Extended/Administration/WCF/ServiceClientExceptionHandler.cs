using System;
using System.Reflection;
using System.ServiceModel;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Exceptions;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCF;

internal class ServiceClientExceptionHandler : ExceptionTranslator
{
	public virtual void TranslateException(Exception e)
	{
		Exception ex = e;
		while (ex is TargetInvocationException && ex.InnerException != null)
		{
			ex = ex.InnerException;
		}
		if (ex is FaultException<AdminExceptionWCF>)
		{
			AdminExceptionWCF detail = (ex as FaultException<AdminExceptionWCF>).Detail;
			throw new AdminException(detail.ErrorCode, ex, detail.Values);
		}
		if (ex is CommunicationException)
		{
			throw new AdminException(ErrorCodeRes.WCFCommunicationError, ex);
		}
		throw new AdminException(ErrorCodeRes.UnKnownError, ex);
	}

	[Obsolete("Use TranslateException(Exception) instead.")]
	public virtual void TranslateException(Exception e, string errorCode, params string[] values)
	{
		throw new AdminException(errorCode, e, values);
	}
}
