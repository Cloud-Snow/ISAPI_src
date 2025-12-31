using System.Runtime.InteropServices;

namespace Microsoft.SharePoint.Search.Internal.Protocols.SharePoint2006;

[Guid("35500004-1005-0000-0000-000000000000")]
public struct sContentDatabaseHeader
{
	[MarshalAs(UnmanagedType.BStr)]
	public string ID;
}
