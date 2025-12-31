using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>This type supports Windows SharePoint Services and is not intended to be used directly from your code.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class HtcMenuClientFiles : Control
{
	public const string kwzMenuClientFilesKey = "MenuClientFilesKey";

	/// <param name="output"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		OutputAndRegisterScript(Page, output, Context);
	}

	/// <param name="page"></param>
	public static bool FIsScriptRegistered(Page page)
	{
		if (page != null)
		{
			return SPPageContentManager.IsClientScriptBlockRegistered(page, "MenuClientFilesKey");
		}
		return false;
	}

	/// <param name="page"></param>
	/// <param name="output"></param>
	public static void OutputAndRegisterScript(Page page, HtmlTextWriter output)
	{
		OutputAndRegisterScript(page, output, null);
	}

	/// <param name="page"></param>
	/// <param name="output"></param>
	/// <param name="context"></param>
	public static void OutputAndRegisterScript(Page page, HtmlTextWriter output, HttpContext context)
	{
		if (context == null)
		{
			context = HttpContext.Current;
		}
		if (page != null && output != null && context != null && HtcMenu.FMenuSupportedOnBrowser(context) && !FIsScriptRegistered(page))
		{
			SPPageContentManager.RegisterClientScriptBlock(page, typeof(Page), "MenuClientFilesKey", HtcMenuUtility.WzScriptRegistration(page, context));
		}
	}

	/// <param name="page"></param>
	public static void RegisterScript(Page page)
	{
		RegisterScript(page, HttpContext.Current);
	}

	/// <param name="page"></param>
	/// <param name="context"></param>
	public static void RegisterScript(Page page, HttpContext context)
	{
		if (page != null && context != null && HtcMenu.FMenuSupportedOnBrowser(context) && !FIsScriptRegistered(page))
		{
			SPPageContentManager.RegisterClientScriptBlock(page, typeof(Page), "MenuClientFilesKey", HtcMenuUtility.WzScriptRegistration(page, context));
		}
	}

	public HtcMenuClientFiles()
	{
	}
}
