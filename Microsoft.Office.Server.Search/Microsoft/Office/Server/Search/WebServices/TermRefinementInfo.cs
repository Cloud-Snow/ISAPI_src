using System.Security.Permissions;
using Microsoft.Office.Server.Search.RefinementUtilities;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.WebServices;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class TermRefinementInfo
{
	public Microsoft.Office.Server.Search.RefinementUtilities.RefinementConfiguration RefinementConfiguration { get; set; }

	public Microsoft.Office.Server.Search.RefinementUtilities.InheritanceMode InheritanceMode { get; set; }

	public Microsoft.Office.Server.Search.RefinementUtilities.TermInfo ConfigurationSource { get; set; }
}
