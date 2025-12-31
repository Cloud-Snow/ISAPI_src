using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using Microsoft.O365.ResourceDiscovery;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Internal.UI.Pulse;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public class DelveAppPromo : UnsecuredLayoutsPageBase
{
	private const string androidAppLink = "http://go.microsoft.com/fwlink/?LinkId=530145";

	private const string iosAppLink = "http://go.microsoft.com/fwlink/?LinkId=532905";

	private SPReliabilityMonitor pageMonitor;

	protected HtmlGenericControl scriptControl;

	protected override bool AllowAnonymousAccess => true;

	protected override bool AllowNullWeb => true;

	protected override string MobilePageUrl
	{
		get
		{
			if (base.Site == null)
			{
				pageMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8394249u), "Site is null");
				return string.Empty;
			}
			return Microsoft.Office.Server.Search.Internal.UI.Pulse.MobileUtils.GetLayoutsFullPath(base.Site, "DelveAppPromo.aspx");
		}
	}

	protected override void OnUnload(EventArgs e)
	{
		base.OnUnload(e);
		pageMonitor.Success();
		pageMonitor.Dispose();
	}

	protected override void OnPreInit(EventArgs e)
	{
		pageMonitor = new SPReliabilityMonitor("DelveAppPromo-PageLifecycle", TaggingUtilities.ReserveTag(8394250u), TaggingUtilities.ReserveTag(8394251u), TaggingUtilities.ReserveTag(8394252u));
		base.OnPreInit(e);
	}

	protected override void OnPreRender(EventArgs e)
	{
		ResourceCatalogPackage resourceCatalogPackage = Microsoft.Office.Server.Search.Internal.UI.Pulse.ResourceCatalogUtils.GetResourceCatalogPackage(base.Request);
		AddJsLinksToControl(scriptControl);
		AddResourceCatalogScript(resourceCatalogPackage, "pulseprereqs");
		AddResourceCatalogScript(resourceCatalogPackage, "pulseapppromo");
		base.OnPreRender(e);
	}

	private void AddResourceCatalogScript(ResourceCatalogPackage resourceCatalog, string scriptName)
	{
		try
		{
			AddExternalJsToControl(resourceCatalog.GetResourceUrl(scriptName, CultureInfo.InvariantCulture, Page), scriptControl);
		}
		catch (ArgumentException ex)
		{
			pageMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8394253u), ex);
		}
	}

	private static void AddExternalJsToControl(string url, Control c)
	{
		c.Controls.Add(new LiteralControl
		{
			Text = "<script src='" + SPHttpUtility.HtmlUrlAttributeEncode(url) + "'></script>"
		});
	}

	private void AddJsLinksToControl(Control c)
	{
		bool flag = false;
		bool flag2 = false;
		string scriptLiteralToEncode = string.Empty;
		if (Microsoft.Office.Server.Search.Internal.UI.Pulse.MobileUtils.IsAndroidRequest(base.Request))
		{
			flag2 = true;
			scriptLiteralToEncode = "http://go.microsoft.com/fwlink/?LinkId=530145";
		}
		else if (Microsoft.Office.Server.Search.Internal.UI.Pulse.MobileUtils.IsIOSRequest(base.Request))
		{
			flag = true;
			scriptLiteralToEncode = "http://go.microsoft.com/fwlink/?LinkId=532905";
		}
		else
		{
			pageMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8394254u), "Neither android nor iOS request.");
		}
		string scriptLiteralToEncode2 = string.Empty;
		if (base.Site == null)
		{
			pageMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8394255u), "Site is null.");
		}
		else
		{
			scriptLiteralToEncode2 = Microsoft.Office.Server.Search.Internal.UI.Pulse.MobileUtils.GetLayoutsFullPath(base.Site, "me.aspx");
		}
		ScriptBlock scriptBlock = new ScriptBlock();
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append($"var g_appLink = '{SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode)}';\r\n");
		stringBuilder.Append($"var g_delveWebUrl = '{SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode2)}';\r\n");
		stringBuilder.Append(string.Format("var g_isIOS = '{0}';\r\n", SPHttpUtility.EcmaScriptStringLiteralEncode(flag ? "1" : "0")));
		stringBuilder.Append(string.Format("var g_isAndroid = '{0}';\r\n", SPHttpUtility.EcmaScriptStringLiteralEncode(flag2 ? "1" : "0")));
		scriptBlock.Controls.Add(new LiteralControl
		{
			Text = stringBuilder.ToString()
		});
		c.Controls.Add(scriptBlock);
	}

	protected override void TryToRedirectMobileAccess()
	{
	}
}
