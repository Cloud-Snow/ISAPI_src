using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Common;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class AdminException : Exception
{
	private readonly string errorMessage;

	public string ErrorCode { get; private set; }

	public string[] MessageValues { get; private set; }

	public override string Message => errorMessage;

	public AdminException(string errorCode, params string[] values)
		: this(errorCode, null, values)
	{
	}

	public AdminException(string errorCode, Exception inner, params string[] values)
		: base("", inner)
	{
		MessageValues = values;
		ErrorCode = errorCode;
		try
		{
			string format = ErrorMessageRes.ResourceManager.GetString(errorCode);
			errorMessage = string.Format(format, values);
		}
		catch (Exception)
		{
			throw new ArgumentException($"Cannot create AdminException for ErrorCode: \"{errorCode}\" and argument array with length: \"{values.Length}\". Make sure that both the errorCode and errorMessage exists and the number of arguments matches the errorMessage");
		}
	}
}
