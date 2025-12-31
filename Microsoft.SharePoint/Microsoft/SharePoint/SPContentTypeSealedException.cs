using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPContentTypeSealedException : SPException
{
	/// <param name="si"></param>
	/// <param name="context"></param>
	protected SPContentTypeSealedException(SerializationInfo si, StreamingContext context)
		: base(si, context)
	{
	}

	public SPContentTypeSealedException()
	{
	}

	/// <param name="msg"></param>
	public SPContentTypeSealedException(string msg)
		: base(msg)
	{
	}

	/// <param name="message"></param>
	/// <param name="e"></param>
	public SPContentTypeSealedException(string message, Exception e)
		: base(message, e)
	{
	}
}
