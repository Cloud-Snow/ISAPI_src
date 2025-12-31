using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;

namespace Microsoft.Office.Server.UserProfiles.ManagementAgent;

[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("System.Web.Services", "2.0.50727.3053")]
public class GetPartitionIdsCompletedEventArgs : AsyncCompletedEventArgs
{
	private object[] results;

	public Guid[] Result
	{
		get
		{
			RaiseExceptionIfNecessary();
			return (Guid[])results[0];
		}
	}

	internal GetPartitionIdsCompletedEventArgs(object[] results, Exception exception, bool cancelled, object userState)
		: base(exception, cancelled, userState)
	{
		this.results = results;
	}
}
