using System.Runtime.InteropServices;

namespace Microsoft.SharePoint.Search.Internal.Protocols;

[Guid("35500004-1014-0000-0000-000000000000")]
public struct sPropValue
{
	[MarshalAs(UnmanagedType.BStr)]
	public string strPropertyName;

	[MarshalAs(UnmanagedType.BStr)]
	public string strValue;

	public uint dwType;
}
