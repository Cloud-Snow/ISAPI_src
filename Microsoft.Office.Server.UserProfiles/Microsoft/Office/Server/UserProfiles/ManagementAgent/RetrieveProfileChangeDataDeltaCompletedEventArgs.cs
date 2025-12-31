using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;

namespace Microsoft.Office.Server.UserProfiles.ManagementAgent;

[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("System.Web.Services", "2.0.50727.3053")]
public class RetrieveProfileChangeDataDeltaCompletedEventArgs : AsyncCompletedEventArgs
{
	private object[] results;

	public ProfileChangeDataContainer Result
	{
		get
		{
			RaiseExceptionIfNecessary();
			return (ProfileChangeDataContainer)results[0];
		}
	}

	internal RetrieveProfileChangeDataDeltaCompletedEventArgs(object[] results, Exception exception, bool cancelled, object userState)
		: base(exception, cancelled, userState)
	{
		this.results = results;
	}
}
