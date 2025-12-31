using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>This class is embedded in "/_controlstemplates/VariationsRootLanding.ascx" to render some default design-time text for Microsoft Office SharePoint Designer 2007.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public sealed class VariationsRootLandingDesignTime : WebControl
{
	protected override void Render(HtmlTextWriter output)
	{
		if (SPUtility.IsDesignTimeRender())
		{
			output.Write(Resources.GetString("VariationsRootLandingDesignTimeMsg"));
		}
		base.Render(output);
	}

	/// <summary>Initializes a new instance of the VariationsRootLandingDesignTime object.</summary>
	public VariationsRootLandingDesignTime()
	{
	}
}
