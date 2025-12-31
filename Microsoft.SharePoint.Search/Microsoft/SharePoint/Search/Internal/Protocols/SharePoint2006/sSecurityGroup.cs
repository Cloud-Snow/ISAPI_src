using System.Runtime.InteropServices;

namespace Microsoft.SharePoint.Search.Internal.Protocols.SharePoint2006;

[Guid("35500004-1016-0000-0000-000000000000")]
public struct sSecurityGroup
{
	[MarshalAs(UnmanagedType.BStr)]
	public string strName;

	[MarshalAs(UnmanagedType.BStr)]
	public string strId;
}
