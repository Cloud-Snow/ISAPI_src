using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Taxonomy.Internal;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Taxonomy.OM.CodeBehind;

/// <summary>Reserved for internal use.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class WebTaggingDialog : LayoutsPageBase
{
	/// <summary>Reserved for internal use.</summary>
	protected Literal dialogTitle;

	private ScriptManager scriptManager;

	protected override bool RequireDefaultLayoutsRights => false;

	protected override SPBasePermissions RightsRequired => SPBasePermissions.Open;

	private ScriptManager ScriptManager
	{
		get
		{
			if (scriptManager == null)
			{
				scriptManager = ScriptManager.GetCurrent(Page);
				if (scriptManager == null)
				{
					throw new InvalidOperationException("ScriptManager not found.");
				}
			}
			return scriptManager;
		}
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		ScriptLink.RegisterScriptAfterUI(Page, "ScriptResources.resx", localizable: false, defer: true);
		ScriptLink.RegisterScriptAfterUI(Page, "SP.js", localizable: false, defer: true);
		ScriptLink.RegisterScriptAfterUI(Page, "SP.Core.js", localizable: false, defer: true);
		ScriptLink.RegisterScriptAfterUI(Page, "CUI.js", localizable: false, defer: true);
		ScriptLink.RegisterScriptAfterUI(Page, "SP.Runtime.js", localizable: false, defer: true);
		ScriptLink.RegisterScriptAfterUI(Page, "SP.UI.Rte.js", localizable: false, defer: true);
		ScriptLink.RegisterScriptAfterUI(Page, "TreeControl.js", localizable: false, defer: true);
		ScriptLink.RegisterScriptAfterUI(Page, "WebTaggingDialog.js", localizable: false, defer: true);
		ScriptLink.RegisterScriptAfterUI(Page, "ScriptForWebTaggingUI.js", localizable: false, defer: true);
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		SPUserEngagement.WriteLog("Taxonomy_WebTaggingDialogLoad");
		string text = CultureInfo.CurrentUICulture.LCID.ToString(CultureInfo.InvariantCulture);
		CssRegistration.Register(SPUtility.GetServerRelativeUrlFromPrefixedUrl("~sitecollection/" + SPUtility.ContextLayoutsFolder + "/" + text + "/styles/WebTaggingUI.css"));
		CssRegistration.Register(SPUtility.GetServerRelativeUrlFromPrefixedUrl("~sitecollection/" + SPUtility.ContextLayoutsFolder + "/" + text + "/styles/termstoremanager.css"));
		Button okButton = ((DialogMaster)base.Master).OkButton;
		okButton.Attributes.Add("onclick", "return Microsoft.SharePoint.Taxonomy.WebTaggingDialog.onOKButtonClicked();");
		if (!okButton.CssClass.Contains("ms-ButtonHeightWidth"))
		{
			okButton.CssClass = "ms-ButtonHeightWidth";
		}
		if (!base.IsPostBack)
		{
			dialogTitle.Text = Resources.GetString("WT_Dialog_Title");
			if (SPRequestParameterUtility.HasParameter(base.Request, "Field"))
			{
				dialogTitle.Text += SPHttpUtility.HtmlEncode(SPHttpUtility.UrlKeyValueDecode(SPRequestParameterUtility.GetValue<string>(base.Request, "Field")));
			}
			((DialogMaster)base.Master).OkButton.Enabled = false;
		}
		else if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException("something");
		}
		base.OnLoad(e);
	}

	/// <summary>Reserved for internal use.</summary>
	public WebTaggingDialog()
	{
	}
}
