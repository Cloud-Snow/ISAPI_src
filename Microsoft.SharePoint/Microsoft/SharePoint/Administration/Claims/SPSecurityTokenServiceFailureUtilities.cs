using System;
using System.Globalization;
using System.ServiceModel;
using Microsoft.IdentityModel.Protocols.WSTrust;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Administration.Claims;

public static class SPSecurityTokenServiceFailureUtilities
{
	public static void ThrowTokenIssuanceFailureException(string errorNamespace, string errorCode)
	{
		if (string.IsNullOrEmpty(errorNamespace))
		{
			throw new ArgumentNullException("errorNamespace");
		}
		if (string.IsNullOrEmpty(errorCode))
		{
			throw new ArgumentNullException("errorCode");
		}
		ULS.SendTraceTag(6157142u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.High, "Throwing token issuance failure exception. ErrorCode: {0}", errorCode);
		InvalidRequestFaultException ex = new InvalidRequestFaultException("http://www.w3.org/2003/05/soap-envelope", "http://docs.oasis-open.org/ws-sx/ws-trust/200512");
		FaultCode subCode = new FaultCode(errorCode, errorNamespace);
		FaultCode subCode2 = new FaultCode("InvalidRequest", ex.Code.Namespace, subCode);
		FaultCode code = new FaultCode(ex.Code.Name, ex.Code.Namespace, subCode2);
		FaultException ex2 = new FaultException(ex.Message, code);
		throw ex2;
	}

	public static bool IsTokenIssuanceFailureException(Exception exception, out string errorNamespace, out string errorCode)
	{
		bool flag = false;
		FaultException ex = exception as FaultException;
		InvalidRequestFaultException ex2 = new InvalidRequestFaultException("http://www.w3.org/2003/05/soap-envelope", "http://docs.oasis-open.org/ws-sx/ws-trust/200512");
		errorNamespace = null;
		errorCode = null;
		if (ex == null)
		{
			flag = false;
		}
		else if (ex.Message == null || !string.Equals(ex2.Message, ex.Message, StringComparison.OrdinalIgnoreCase))
		{
			flag = false;
		}
		else if (ex.Code == null || ex.Code.Name == null || !string.Equals(ex2.Code.Name, ex.Code.Name, StringComparison.OrdinalIgnoreCase))
		{
			flag = false;
		}
		else if (ex.Code.Namespace == null || !string.Equals(ex2.Code.Namespace, ex.Code.Namespace, StringComparison.OrdinalIgnoreCase))
		{
			flag = false;
		}
		else if (ex.Code.SubCode == null || ex.Code.SubCode.Name == null || !string.Equals(ex.Code.SubCode.Name, "InvalidRequest", StringComparison.OrdinalIgnoreCase))
		{
			flag = false;
		}
		else if (ex.Code.SubCode.Namespace == null || !string.Equals(ex2.Code.Namespace, ex.Code.SubCode.Namespace, StringComparison.OrdinalIgnoreCase))
		{
			flag = false;
		}
		else if (ex.Code.SubCode.SubCode == null || ex.Code.SubCode.SubCode.Name == null || ex.Code.SubCode.SubCode.Namespace == null)
		{
			flag = false;
		}
		else
		{
			flag = true;
			errorNamespace = ex.Code.SubCode.SubCode.Namespace;
			errorCode = ex.Code.SubCode.SubCode.Name;
		}
		return flag;
	}

	public static bool IsTokenIssuanceFailureExceptionInNameSpace(Exception exception, string errorNamespace)
	{
		if (string.IsNullOrEmpty(errorNamespace))
		{
			throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentUICulture, "StringNullOrEmptyMessage", "errorNamespace"), "errorNamespace");
		}
		bool result = false;
		string errorNamespace2 = null;
		string errorCode = null;
		if (IsTokenIssuanceFailureException(exception, out errorNamespace2, out errorCode))
		{
			result = string.Equals(errorNamespace2, errorNamespace, StringComparison.OrdinalIgnoreCase);
		}
		return result;
	}

	public static bool IsSpecificTokenIssuanceFailureException(Exception exception, string errorNamespace, string errorCode)
	{
		if (string.IsNullOrEmpty(errorNamespace))
		{
			throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentUICulture, "StringNullOrEmptyMessage", "errorNamespace"), "errorNamespace");
		}
		if (string.IsNullOrEmpty(errorCode))
		{
			throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentUICulture, "StringNullOrEmptyMessage", "errorCode"), "errorCode");
		}
		bool result = false;
		string errorNamespace2 = null;
		string errorCode2 = null;
		if (IsTokenIssuanceFailureException(exception, out errorNamespace2, out errorCode2))
		{
			result = string.Equals(errorNamespace2, errorNamespace, StringComparison.OrdinalIgnoreCase) && string.Equals(errorCode2, errorCode, StringComparison.OrdinalIgnoreCase);
		}
		return result;
	}
}
