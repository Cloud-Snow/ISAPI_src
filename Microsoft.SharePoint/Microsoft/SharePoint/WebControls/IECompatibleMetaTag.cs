using System.Collections.Generic;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[ToolboxData("<{0}:IECompatibleMetaTag runat=\"server\" />")]
public sealed class IECompatibleMetaTag : SPControl
{
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter writer)
	{
		bool flag = false;
		bool flag2 = false;
		VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
		if (globalSnapshot != null)
		{
			IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.IEEdgeMode, new KeyValuePair<string, string>[0]);
			if (expFeature != null && expFeature.Enabled)
			{
				flag = true;
			}
			IExpFeatureToggle expFeature2 = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.IEBrowserDetection, new KeyValuePair<string, string>[0]);
			if (expFeature2 != null && expFeature2.Enabled)
			{
				flag2 = true;
			}
		}
		if (flag)
		{
			writer.Write("<meta http-equiv=\"X-UA-Compatible\" content=\"IE=edge\"/>");
		}
		else
		{
			writer.Write("<meta http-equiv=\"X-UA-Compatible\" content=\"IE=10\"/>");
		}
		if (flag2)
		{
			writer.Write("<script type='text/javascript'>var _browserisFlight = true;</script>");
		}
	}
}
