using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Represents an exception that is thrown when the Business Data Catalog cannot successfully make a connection to the back-end business application. </summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class CannotConnectException : RuntimeException
{
	public CannotConnectException()
	{
	}

	/// <param name="message"></param>
	public CannotConnectException(string message)
		: base(message)
	{
	}

	/// <param name="message"></param>
	/// <param name="inner"></param>
	public CannotConnectException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	protected CannotConnectException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}

	public override string ToString()
	{
		string text = Message + ((base.InnerException != null) ? (" (" + base.InnerException.Message + ")\n") : "\n");
		text = text + "\nStack Trace: " + StackTrace + "\n";
		if (base.InnerException != null)
		{
			text += "\n------------------------\n";
			text += "Inner Exception: \n";
			text = text + base.InnerException.ToString() + "\n";
		}
		return text;
	}
}
