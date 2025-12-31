using System.Runtime.InteropServices;

namespace Microsoft.SharePoint.Search.Internal.Protocols.SharePointPortal2003;

[Guid("35500004-1010-0000-0000-000000000000")]
public struct SPSItem
{
	[MarshalAs(UnmanagedType.BStr)]
	public string ID;

	[MarshalAs(UnmanagedType.BStr)]
	public string LastModified;
}
