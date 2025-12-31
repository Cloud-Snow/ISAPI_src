using System.Security.Permissions;
using System.Web.UI.Design;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public sealed class DesignTimeHtmlProviderDesigner : ControlDesigner
{
	public override string GetDesignTimeHtml()
	{
		if (base.Component is IDesignTimeHtmlProvider designTimeHtmlProvider)
		{
			return designTimeHtmlProvider.GetDesignTimeHtml();
		}
		return base.GetDesignTimeHtml();
	}
}
