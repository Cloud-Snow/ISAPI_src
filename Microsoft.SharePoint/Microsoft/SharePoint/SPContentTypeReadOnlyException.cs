using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPContentTypeReadOnlyException : SPException
{
	/// <param name="si"></param>
	/// <param name="context"></param>
	protected SPContentTypeReadOnlyException(SerializationInfo si, StreamingContext context)
		: base(si, context)
	{
	}

	public SPContentTypeReadOnlyException()
	{
	}

	/// <param name="msg"></param>
	public SPContentTypeReadOnlyException(string msg)
		: base(msg)
	{
	}

	/// <param name="message"></param>
	/// <param name="e"></param>
	public SPContentTypeReadOnlyException(string message, Exception e)
		: base(message, e)
	{
	}
}
