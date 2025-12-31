using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class QueryRuleTaxonomy : SearchObjectAdminPageBase
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected System.Web.UI.WebControls.Label pageLevelError;

	protected TaxonomyItemPicker managedTaxonomyItemPicker;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		pageLevelError.Visible = false;
		pageLevelError.Text = SPHttpUtility.HtmlEncode(string.Empty);
		pageTitle.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_ImportFromTaxonomy_Title);
		pageHeader.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_ImportFromTaxonomy_Title);
	}

	protected void OnClickOK(object sender, EventArgs e)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(Page.Request, "request");
		_ = string.Empty;
		if (!base.IsValid)
		{
			return;
		}
		string text = Page.Request["controlid"];
		string text2 = Page.Request["persistId"];
		string text3 = Page.Request["selId"];
		string text4 = Page.Request["peopleDescr"];
		string text5 = Page.Request["startQueryId"];
		string text6 = Page.Request["endQueryId"];
		string text7 = Page.Request["conditionId"];
		Guid termStoreId = managedTaxonomyItemPicker.TermStoreId;
		Guid termSetId = managedTaxonomyItemPicker.TermSetId;
		Guid termId = managedTaxonomyItemPicker.TermId;
		if (termStoreId == Guid.Empty || termSetId == Guid.Empty)
		{
			pageLevelError.Visible = true;
			pageLevelError.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_ImportFromTaxonomy_NoTermSelected));
			return;
		}
		TaxonomySession taxonomySession = new TaxonomySession(SPContext.Current.Site);
		Microsoft.SharePoint.Taxonomy.TermStore termStore = taxonomySession.TermStores[termStoreId];
		if (termStore == null)
		{
			pageLevelError.Visible = true;
			pageLevelError.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_ImportFromTaxonomy_InvalidTermStore));
			return;
		}
		TermSet termSet = termStore.GetTermSet(termSetId);
		if (termSet == null)
		{
			pageLevelError.Visible = true;
			pageLevelError.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_ImportFromTaxonomy_InvalidTermSet));
			return;
		}
		string empty = string.Empty;
		if (termId != Guid.Empty)
		{
			Term term = termSet.GetTerm(termId);
			if (term == null)
			{
				pageLevelError.Visible = true;
				pageLevelError.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_ImportFromTaxonomy_InvalidTerm));
				return;
			}
			empty = term.Name;
		}
		else
		{
			empty = termSet.Name;
		}
		string text8 = string.Format(CultureInfo.InvariantCulture, "{0};{1};{2}", new object[3]
		{
			termStoreId.ToString(),
			termSetId.ToString(),
			termId.ToString()
		});
		if (SPContext.Current.IsPopUI)
		{
			ScriptManager.RegisterStartupScript(this, GetType(), "__OKBUTTON__", "<script type=\"text/javascript\">\r\n                        var ret = new Array();\r\n                        ret['ControlId'] = '" + text + "'\r\n                        ret['persistId'] = '" + text2 + "'\r\n                        ret['selId'] = '" + text3 + "'\r\n                        ret['DisplayName'] = '" + empty + "'\r\n                        ret['DictData'] = '" + text8 + "'\r\n                        ret['PeopleDescr'] = '" + text4 + "'\r\n                        ret['startQueryId'] = '" + text5 + "'\r\n                        ret['endQueryId'] = '" + text6 + "'\r\n                        ret['conditionId'] = '" + text7 + "'\r\n                        window.frameElement.commonModalDialogClose(1, ret);\r\n                        </script>", addScriptTags: false);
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
