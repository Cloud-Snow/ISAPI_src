using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;

namespace Microsoft.SharePoint.Client.Application;

[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("wsdl", "2.0.50727.42")]
public class LoginCompletedEventArgs : AsyncCompletedEventArgs
{
	private object[] results;

	public LoginResult Result
	{
		get
		{
			RaiseExceptionIfNecessary();
			return (LoginResult)results[0];
		}
	}

	internal LoginCompletedEventArgs(object[] results, Exception exception, bool cancelled, object userState)
		: base(exception, cancelled, userState)
	{
		this.results = results;
	}
}
