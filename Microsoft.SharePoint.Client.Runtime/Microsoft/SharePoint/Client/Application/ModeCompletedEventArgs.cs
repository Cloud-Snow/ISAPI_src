using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;

namespace Microsoft.SharePoint.Client.Application;

[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("wsdl", "2.0.50727.42")]
public class ModeCompletedEventArgs : AsyncCompletedEventArgs
{
	private object[] results;

	public AuthenticationMode Result
	{
		get
		{
			RaiseExceptionIfNecessary();
			return (AuthenticationMode)results[0];
		}
	}

	internal ModeCompletedEventArgs(object[] results, Exception exception, bool cancelled, object userState)
		: base(exception, cancelled, userState)
	{
		this.results = results;
	}
}
