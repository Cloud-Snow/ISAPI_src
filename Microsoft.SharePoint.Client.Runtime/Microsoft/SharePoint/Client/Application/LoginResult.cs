using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;
using System.Xml.Serialization;

namespace Microsoft.SharePoint.Client.Application;

[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("wsdl", "2.0.50727.42")]
[Serializable]
[XmlType(Namespace = "http://schemas.microsoft.com/sharepoint/soap/")]
public class LoginResult
{
	private string cookieNameField;

	private LoginErrorCode errorCodeField;

	private int timeoutSecondsField;

	public string CookieName
	{
		get
		{
			return cookieNameField;
		}
		set
		{
			cookieNameField = value;
		}
	}

	public LoginErrorCode ErrorCode
	{
		get
		{
			return errorCodeField;
		}
		set
		{
			errorCodeField = value;
		}
	}

	public int TimeoutSeconds
	{
		get
		{
			return timeoutSecondsField;
		}
		set
		{
			timeoutSecondsField = value;
		}
	}

	public LoginResult()
	{
	}
}
