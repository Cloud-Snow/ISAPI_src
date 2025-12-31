using System.Security.Permissions;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Infrastructure;

/// <summary>Obsolete. Use the <see cref="T:Microsoft.Office.Server.Utilities.SharePointTimeZone" /> class instead.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SharePointTimeZone : Microsoft.Office.Server.Utilities.SharePointTimeZone
{
	/// <summary>Obsolete</summary>
	/// <param name="nID"></param>
	public SharePointTimeZone(int nID)
		: base(nID)
	{
	}
}
