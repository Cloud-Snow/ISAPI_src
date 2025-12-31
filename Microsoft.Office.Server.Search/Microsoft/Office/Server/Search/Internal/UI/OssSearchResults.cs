using System.Security.Permissions;
using Microsoft.SharePoint;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public class OssSearchResults : LayoutsPageBase
{
	internal const SPBasePermissions PermissionMask = SPBasePermissions.Open | SPBasePermissions.ViewPages;

	protected override bool AllowAnonymousAccess => true;

	protected override SPBasePermissions RightsRequired => SPBasePermissions.Open | SPBasePermissions.ViewPages;

	protected override bool RequireDefaultLayoutsRights => false;
}
