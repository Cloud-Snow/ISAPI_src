using System;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Administration.Query;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class QueryRuleAddSource : SearchObjectAdminPageBase
{
	protected DropDownList federatedSources;

	protected InputFormTextBox sourceControlHidden;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (!base.IsPostBack)
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(Page.Request, "request");
			string text = Page.Request["ssa"];
			_ = Page.Request["sourceControl"];
			Guid result = Guid.Empty;
			if (!Guid.TryParse(text, out result))
			{
				ErrorUtility.RedirectToStandardErrorPage(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryRule_SSAIncorrect_Error), text));
				return;
			}
			FederationManager federationManager = null;
			Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.PopulateResultSourceDropDownList(manager: (_PageLevel != SearchObjectLevel.Ssa) ? new FederationManager(_SearchApplication as SearchServiceApplicationProxy) : new FederationManager(_SearchApplication as SearchServiceApplication), dropdownList: federatedSources, owner: _PageOwner, level: _PageLevel ?? SearchObjectLevel.Ssa);
			federatedSources.Focus();
		}
	}

	protected void OnClickSave(object sender, EventArgs e)
	{
		if (Page.IsValid)
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(Page.Request, "request");
			string text = federatedSources.SelectedItem.Text;
			string value = federatedSources.SelectedItem.Value;
			string scriptLiteralToEncode = Page.Request["sourceControl"];
			string scriptLiteralToEncode2 = Page.Request["persistId"];
			if (SPContext.Current.IsPopUI)
			{
				ScriptManager.RegisterStartupScript(this, GetType(), "__OKBUTTON__", "<script type=\"text/javascript\">\r\n                    var ret = new Array();\r\n                    ret['sourceControl'] = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "'\r\n                    ret['sourceName'] = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(text) + "'\r\n                    ret['sourceId'] = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(value) + "'\r\n                    ret['persistId'] = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode2) + "'\r\n                    window.frameElement.commonModalDialogClose(1, ret);\r\n                    </script>", addScriptTags: false);
			}
		}
	}

	protected void OnClickCancel(object sender, EventArgs e)
	{
		if (SPContext.Current.IsPopUI)
		{
			ScriptManager.RegisterStartupScript(this, GetType(), "__CANCELBUTTON__", "<script type=\"text/javascript\">\r\n                     window.frameElement.commonModalDialogClose(0, null);\r\n                     </script>", addScriptTags: false);
		}
	}
}
