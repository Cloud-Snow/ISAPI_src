using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Search;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ProtocolHandlerProperty
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string Name;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public VarEnum Type;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public object Value;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public ProtocolHandlerProperty()
	{
	}
}
