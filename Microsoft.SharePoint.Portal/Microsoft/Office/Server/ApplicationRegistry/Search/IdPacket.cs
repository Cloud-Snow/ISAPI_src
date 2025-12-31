using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Search;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class IdPacket
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string Id;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public long TimeStamp;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public IdPacket()
	{
	}
}
