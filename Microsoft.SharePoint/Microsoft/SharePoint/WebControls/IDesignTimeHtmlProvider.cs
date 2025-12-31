using System.Security.Permissions;
using System.Web;

namespace Microsoft.SharePoint.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public interface IDesignTimeHtmlProvider
{
	/// <summary>Returns the HTML that is used to represent the control at design time.</summary>
	/// <returns>A string that contains the HTML.</returns>
	string GetDesignTimeHtml();
}
