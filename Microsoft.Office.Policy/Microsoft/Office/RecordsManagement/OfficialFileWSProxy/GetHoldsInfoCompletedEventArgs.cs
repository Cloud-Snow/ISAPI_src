using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;

namespace Microsoft.Office.RecordsManagement.OfficialFileWSProxy;

[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("wsdl", "2.0.50727.1432")]
public class GetHoldsInfoCompletedEventArgs : AsyncCompletedEventArgs
{
	private object[] results;

	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.RecordsManagement.OfficialFileWSProxy.HoldInfo" />
	/// .</returns>
	public HoldInfo[] Result
	{
		get
		{
			RaiseExceptionIfNecessary();
			return (HoldInfo[])results[0];
		}
	}

	internal GetHoldsInfoCompletedEventArgs(object[] results, Exception exception, bool cancelled, object userState)
		: base(exception, cancelled, userState)
	{
		this.results = results;
	}
}
