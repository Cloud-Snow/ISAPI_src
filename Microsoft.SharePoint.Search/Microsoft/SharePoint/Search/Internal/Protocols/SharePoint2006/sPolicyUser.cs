using System.Runtime.InteropServices;

namespace Microsoft.SharePoint.Search.Internal.Protocols.SharePoint2006;

[Guid("35500004-1018-0000-0000-000000000000")]
public struct sPolicyUser
{
	[MarshalAs(UnmanagedType.BStr)]
	public string strLogin;

	[MarshalAs(UnmanagedType.BStr)]
	public string strSID;

	public bool fViewPages;

	public bool fDenyViewPages;

	public bool fViewListItems;

	public bool fDenyViewListItems;

	public bool fManageLists;

	public bool fDenyManageLists;

	public bool fOpenListItems;

	public bool fDenyOpenListItems;

	public bool fViewFormPages;

	public bool fDenyViewFormPages;
}
