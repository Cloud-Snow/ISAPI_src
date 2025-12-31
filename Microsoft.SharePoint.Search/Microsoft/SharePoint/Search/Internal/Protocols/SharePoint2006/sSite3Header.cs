using System.Runtime.InteropServices;

namespace Microsoft.SharePoint.Search.Internal.Protocols.SharePoint2006;

[Guid("35500004-1004-0000-0000-000000000000")]
public struct sSite3Header
{
	[MarshalAs(UnmanagedType.BStr)]
	public string Url;

	[MarshalAs(UnmanagedType.BStr)]
	public string ID;

	[MarshalAs(UnmanagedType.BStr)]
	public string LastModified;

	[MarshalAs(UnmanagedType.BStr)]
	public string TenantID;
}
