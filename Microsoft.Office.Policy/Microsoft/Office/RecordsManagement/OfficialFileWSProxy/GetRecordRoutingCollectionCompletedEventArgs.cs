using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;

namespace Microsoft.Office.RecordsManagement.OfficialFileWSProxy;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("wsdl", "2.0.50727.1432")]
public class GetRecordRoutingCollectionCompletedEventArgs : AsyncCompletedEventArgs
{
	private object[] results;

	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public string Result
	{
		get
		{
			RaiseExceptionIfNecessary();
			return (string)results[0];
		}
	}

	internal GetRecordRoutingCollectionCompletedEventArgs(object[] results, Exception exception, bool cancelled, object userState)
		: base(exception, cancelled, userState)
	{
		this.results = results;
	}
}
