using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Taxonomy.Internal;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Taxonomy.OM.CodeBehind;

/// <summary>Reserved for internal use.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class Disambiguation : LayoutsPageBase
{
	/// <summary>Reserved for internal use.</summary>
	protected Literal dialogDescription;

	/// <summary>Reserved for internal use.</summary>
	protected TextBox isKeyword;

	/// <summary>Reserved for internal use.</summary>
	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		ScriptLink.RegisterScriptAfterUI(Page, "SP.js", localizable: false, defer: true);
		ScriptLink.RegisterScriptAfterUI(Page, "TaggingDialog.js", localizable: false, defer: true);
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		if (base.IsPostBack && !SPUtility.ValidateFormDigest())
		{
			throw new SPException(Resources.GetString("TSMTDataCorruption"));
		}
		CssRegistration.Register(SPUtility.GetServerRelativeUrlFromPrefixedUrl("~sitecollection/" + SPUtility.ContextLayoutsFolder + "/" + CultureInfo.CurrentUICulture.LCID.ToString(CultureInfo.InvariantCulture) + "/styles/WebTaggingUI.css"));
		ScriptLink.RegisterScriptAfterUI(Page, "ScriptResources.resx", localizable: false, defer: true);
		dialogDescription.Text = SPHttpUtility.HtmlEncode(Resources.GetString("AmbiguousTerm"));
		if (Page.IsPostBack)
		{
			Context.Response.Write("<script>var dlg = window.top.g_childDialog; if (dlg) { dlg.close(1); }</script>");
		}
		base.OnLoad(e);
	}

	/// <summary>Reserved for internal use.</summary>
	public Disambiguation()
	{
	}
}
