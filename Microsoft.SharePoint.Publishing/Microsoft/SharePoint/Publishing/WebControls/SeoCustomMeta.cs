using System;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

[MdsCompliant(IsCompliant = true)]
internal sealed class SeoCustomMeta : WebControl
{
	private string customMeta;

	protected override void OnPreRender(EventArgs args)
	{
		using (new SPMonitoredScope("SeoCustomMeta.OnPreRender", 5u, new SPSqlQueryCounter(0)))
		{
			using SeoSettings seoSettings = SeoSettingsFactory.CreateSeoSettings(SPContext.Current.Site, SPContext.Current);
			if (seoSettings.IncludeCustomMetaTag)
			{
				customMeta = seoSettings.CustomMetaTag;
			}
		}
	}

	[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
	protected override void Render(HtmlTextWriter writer)
	{
		if (customMeta != null)
		{
			writer.Write(customMeta);
		}
	}
}
