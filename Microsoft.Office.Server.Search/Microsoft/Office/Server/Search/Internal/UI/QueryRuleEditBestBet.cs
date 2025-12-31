using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query.Rules;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class QueryRuleEditBestBet : SearchObjectAdminPageBase
{
	protected Label pageLevelError;

	protected SPPageStatusSetter pageStatus;

	protected HtmlGenericControl chooseForm;

	protected RadioButton newPromotedResult;

	protected RadioButton existingPromotedResult;

	protected TextBox urlTextBox;

	protected CheckBox visualPromotedResultCheckBox;

	protected TextBox titleTextBox;

	protected InputFormRequiredFieldValidator valTitle;

	protected TextBox descriptionTextBox;

	protected InputFormCustomValidator urlError;

	protected TextBox filterTextBox;

	protected ListBox lstPromotedResults;

	protected Label valSelectedBestBet;

	protected HtmlGenericControl AddPromotedResult;

	protected HtmlGenericControl SelectExistingPromotedResult;

	protected Literal pageTitle;

	protected Literal pageHeader;

	protected Button btnCancel;

	protected Button cmdOK;

	private Microsoft.Office.Server.Search.Administration.BestBetData[] rulePromotedResults;

	protected HiddenField promotedResultsHidden;

	protected HiddenField bbIdHidden;

	protected HiddenField fltResultsHidden;

	private SearchObjectFilter filter;

	private QueryRuleManager queryRuleManager;

	private Guid queryRuleId;

	internal bool ViewMode { get; set; }

	private void Page_PreRender(object sender, EventArgs e)
	{
		if (base.IsPostBack)
		{
			return;
		}
		if (!string.IsNullOrEmpty(bbIdHidden.Value))
		{
			if (ViewMode)
			{
				pageTitle.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewPromotedResult_PageTitle_Text));
				pageHeader.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewPromotedResult_PageTitle_Text));
			}
			else
			{
				pageTitle.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditPromotedResult_PageTitle_Text));
				pageHeader.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditPromotedResult_PageTitle_Text));
			}
			chooseForm.Visible = false;
			newPromotedResult.Visible = false;
			existingPromotedResult.Visible = false;
			Guid id = Guid.Parse(bbIdHidden.Value);
			Microsoft.Office.Server.Search.Query.Rules.BestBet bestBet = GetExistingPromotedResult(id);
			if (bestBet != null)
			{
				int promotedResultRuleCount = GetPromotedResultRuleCount(id);
				if (promotedResultRuleCount > 1)
				{
					string empty = string.Empty;
					empty = ((!ViewMode) ? string.Format(CultureInfo.CurrentUICulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditPromotedResult_RuleCount_Label), new object[1] { promotedResultRuleCount }) : string.Format(CultureInfo.CurrentUICulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditPromotedResult_RuleCountViewMode_Label), new object[1] { promotedResultRuleCount }));
					pageStatus.AddStatus(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryRule_StatusTitle), empty, SPPageStatusColor.Blue);
				}
			}
		}
		else
		{
			pageTitle.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddPromotedResult_PageTitle_Text));
			pageHeader.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddPromotedResult_PageTitle_Text));
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		pageLevelError.Visible = false;
		pageLevelError.Text = SPHttpUtility.HtmlEncode(string.Empty);
		urlError.IsValid = true;
		urlError.ErrorMessage = SPHttpUtility.HtmlEncode(string.Empty);
		valSelectedBestBet.Visible = false;
		valSelectedBestBet.Text = SPHttpUtility.HtmlEncode(string.Empty);
		fltResultsHidden.Value = SPHttpUtility.HtmlEncode(string.Empty);
		string value = promotedResultsHidden.Value;
		rulePromotedResults = Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.DeserializeBestBets(value);
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(Page.Request, "request");
		ViewMode = !string.IsNullOrEmpty(Page.Request["view"]);
		if (ViewMode)
		{
			btnCancel.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultSources_OK_ButtonText);
		}
		string text = Page.Request["ssa"];
		Guid result = Guid.Empty;
		if (!Guid.TryParse(text, out result))
		{
			ErrorUtility.RedirectToStandardErrorPage(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryRule_SSAIncorrect_Error), text));
			return;
		}
		string text2 = Page.Request["bbId"];
		bbIdHidden.Value = SPHttpUtility.HtmlEncode(text2);
		string input = Page.Request["ruleId"];
		if (!Guid.TryParse(input, out queryRuleId))
		{
			queryRuleId = Guid.Empty;
		}
		queryRuleManager = null;
		if (_PageLevel == SearchObjectLevel.Ssa)
		{
			queryRuleManager = new QueryRuleManager(_SearchApplication as SearchServiceApplication);
		}
		else
		{
			queryRuleManager = new QueryRuleManager(_SearchApplication as SearchServiceApplicationProxy);
		}
		filter = new SearchObjectFilter(_PageOwner);
		filter.IncludeHigherLevel = true;
		if (!base.IsPostBack && string.IsNullOrEmpty(text2))
		{
			FillExistingResults(string.Empty);
		}
		if (!base.IsPostBack)
		{
			titleTextBox.Focus();
		}
		if (base.IsPostBack)
		{
			if (existingPromotedResult.Checked)
			{
				valTitle.Enabled = false;
			}
			else
			{
				valTitle.Enabled = true;
			}
		}
		base.OnLoad(e);
	}

	protected override void OnPreRender(EventArgs e)
	{
		if (ViewMode)
		{
			chooseForm.Disabled = true;
			newPromotedResult.Enabled = false;
			existingPromotedResult.Enabled = false;
			urlTextBox.Enabled = false;
			visualPromotedResultCheckBox.Enabled = false;
			titleTextBox.Enabled = false;
			descriptionTextBox.Enabled = false;
			urlError.Enabled = false;
			filterTextBox.Enabled = false;
			lstPromotedResults.Enabled = false;
			AddPromotedResult.Disabled = true;
			SelectExistingPromotedResult.Disabled = false;
			cmdOK.Visible = false;
		}
		base.OnPreRender(e);
	}

	private void FillExistingResults(string flt)
	{
		lstPromotedResults.Items.Clear();
		lstPromotedResults.SelectedIndex = -1;
		ArrayList arrayList = new ArrayList();
		Microsoft.Office.Server.Search.Query.Rules.BestBetCollection bestBets = queryRuleManager.GetBestBets(filter);
		foreach (Microsoft.Office.Server.Search.Query.Rules.BestBet item2 in bestBets)
		{
			if (string.IsNullOrEmpty(flt) || item2.Title.IndexOf(flt, StringComparison.OrdinalIgnoreCase) >= 0 || (!(item2.Url == null) && item2.Url.ToString().IndexOf(flt, StringComparison.OrdinalIgnoreCase) >= 0))
			{
				arrayList.Add(item2.Url);
				ListItem item = new ListItem(string.Format(CultureInfo.CurrentUICulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.PromotedResult_ExistingResultsFormat), new object[2]
				{
					item2.Title,
					(item2.Url != null) ? item2.Url.ToString() : string.Empty
				}), item2.Id.ToString());
				lstPromotedResults.Items.Add(item);
			}
		}
	}

	private Microsoft.Office.Server.Search.Query.Rules.BestBet GetExistingPromotedResult(Uri url)
	{
		Microsoft.Office.Server.Search.Query.Rules.BestBetCollection bestBets = queryRuleManager.GetBestBets(filter);
		if (bestBets.Contains(url))
		{
			return bestBets[url];
		}
		return null;
	}

	private Microsoft.Office.Server.Search.Query.Rules.BestBet GetExistingPromotedResult(Guid Id)
	{
		Microsoft.Office.Server.Search.Query.Rules.BestBetCollection bestBets = queryRuleManager.GetBestBets(filter);
		if (bestBets.Contains(Id))
		{
			return bestBets[Id];
		}
		return null;
	}

	private int GetPromotedResultRuleCount(Guid Id)
	{
		QueryRuleCollection queryRules = queryRuleManager.GetQueryRules(filter);
		int num = 0;
		foreach (QueryRule item in queryRules)
		{
			if (item.Id == queryRuleId)
			{
				continue;
			}
			AssignBestBetsAction assignBestBetsAction = item.AssignBestBetsAction;
			if (assignBestBetsAction == null)
			{
				continue;
			}
			foreach (Guid bestBetId in assignBestBetsAction.BestBetIds)
			{
				if (bestBetId == Id)
				{
					num++;
				}
			}
		}
		return num + 1;
	}

	protected void OnClickOK(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			return;
		}
		List<Microsoft.Office.Server.Search.Administration.BestBetData> list = new List<Microsoft.Office.Server.Search.Administration.BestBetData>();
		if (existingPromotedResult.Checked)
		{
			bool flag = false;
			foreach (ListItem item3 in lstPromotedResults.Items)
			{
				if (item3.Selected)
				{
					Microsoft.Office.Server.Search.Administration.BestBetData item = default(Microsoft.Office.Server.Search.Administration.BestBetData);
					Guid id = new Guid(item3.Value);
					Microsoft.Office.Server.Search.Query.Rules.BestBet bestBet = GetExistingPromotedResult(id);
					if (bestBet == null)
					{
						pageLevelError.Visible = true;
						pageLevelError.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.PromotedResult_MissedPromotedResultError));
						AddPromotedResult.Attributes.Add("style", "display:none");
						SelectExistingPromotedResult.Attributes.Add("style", "display:block");
						FillExistingResults(filterTextBox.Text);
						return;
					}
					item.Id = id.ToString();
					item.Url = ((bestBet.Url != null) ? bestBet.Url.ToString() : string.Empty);
					item.Title = bestBet.Title;
					item.Description = bestBet.Description.Replace("\r\n", " ");
					item.IsVisual = bestBet.IsVisualBestBet;
					list.Add(item);
					flag = true;
				}
			}
			if (!flag)
			{
				valSelectedBestBet.Visible = true;
				valSelectedBestBet.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.PromotedResult_NoPromotedResultSelectedError));
				AddPromotedResult.Attributes.Add("style", "display:none");
				SelectExistingPromotedResult.Attributes.Add("style", "display:block");
				FillExistingResults(filterTextBox.Text);
				return;
			}
		}
		else
		{
			Microsoft.Office.Server.Search.Administration.BestBetData item2 = default(Microsoft.Office.Server.Search.Administration.BestBetData);
			bool flag2 = false;
			if (string.IsNullOrEmpty(bbIdHidden.Value))
			{
				flag2 = true;
			}
			else
			{
				item2.Id = bbIdHidden.Value;
			}
			Uri uri = null;
			try
			{
				string text = urlTextBox.Text.Trim();
				uri = ((!string.IsNullOrEmpty(text)) ? new Uri(text) : null);
				if (uri != null)
				{
					if (rulePromotedResults != null)
					{
						for (int i = 0; i < rulePromotedResults.Length; i++)
						{
							if ((flag2 || rulePromotedResults[i].Id != item2.Id) && string.Equals(rulePromotedResults[i].Url, uri.ToString(), StringComparison.InvariantCultureIgnoreCase))
							{
								pageLevelError.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.PromotedResult_DuplicateError);
								pageLevelError.Visible = true;
								return;
							}
						}
					}
					Microsoft.Office.Server.Search.Query.Rules.BestBet bestBet2 = GetExistingPromotedResult(uri);
					if (bestBet2 != null && (flag2 || !item2.Id.Equals(bestBet2.Id.ToString(), StringComparison.OrdinalIgnoreCase)))
					{
						pageLevelError.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.PromotedResult_DuplicateError);
						pageLevelError.Visible = true;
						return;
					}
				}
			}
			catch (UriFormatException)
			{
				urlError.ErrorMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BestBet_InvalidUrl);
				urlError.IsValid = false;
				return;
			}
			string description = descriptionTextBox.Text.Replace("\r\n", " ");
			bool flag3 = visualPromotedResultCheckBox.Checked;
			Microsoft.Office.Server.Search.Query.Rules.BestBetCollection bestBets = queryRuleManager.GetBestBets(new SearchObjectFilter(_PageOwner));
			if (flag2)
			{
				Microsoft.Office.Server.Search.Query.Rules.BestBet bestBet3 = bestBets.CreateBestBet(titleTextBox.Text, uri, description, flag3, deleteIfUnused: true);
				item2.Id = bestBet3.Id.ToString();
			}
			else
			{
				Guid id2 = new Guid(item2.Id);
				if (bestBets.Contains(id2))
				{
					Microsoft.Office.Server.Search.Query.Rules.BestBet bb = bestBets[id2];
					UpdateBestBet(bb, uri, titleTextBox.Text, description, flag3);
				}
				else
				{
					Microsoft.Office.Server.Search.Query.Rules.BestBet bestBet4 = bestBets.CreateBestBet(titleTextBox.Text, uri, description, flag3, deleteIfUnused: true);
					item2.Id = bestBet4.Id.ToString();
				}
			}
			item2.Title = titleTextBox.Text;
			item2.Url = ((uri != null) ? uri.ToString() : string.Empty);
			item2.Description = descriptionTextBox.Text.Replace("\r\n", " ");
			item2.IsVisual = flag3;
			list.Add(item2);
		}
		string scriptLiteralToEncode = Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.SerializeBestBets(list.ToArray());
		string scriptLiteralToEncode2 = Page.Request["updatesControlId"];
		string scriptLiteralToEncode3 = Page.Request["bbTable"];
		string scriptLiteralToEncode4 = Page.Request["bbIdCtrl"];
		if (SPContext.Current.IsPopUI)
		{
			ScriptManager.RegisterStartupScript(this, GetType(), "__OKBUTTON__", "<script type='text/javascript'> \r\n                    var ret = new Array();\r\n                    ret['bbId'] = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(bbIdHidden.Value) + "'\r\n                    ret['bbIdCtrl'] = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode4) + "'\r\n                    ret['bbTable'] = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode3) + "'\r\n                    ret['updatesControlId'] = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode2) + "'\r\n                    ret['data'] = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "'\r\n                    window.frameElement.commonModalDialogClose(1, ret);\r\n                    </script>", addScriptTags: false);
		}
	}

	internal static void UpdateBestBet(Microsoft.Office.Server.Search.Query.Rules.BestBet bb, Uri url, string title, string description, bool visual)
	{
		bool flag = false;
		if (bb.Url != url)
		{
			bb.Url = url;
			flag = true;
		}
		if (!bb.Title.Equals(title, StringComparison.Ordinal))
		{
			bb.Title = title;
			flag = true;
		}
		if (!bb.Description.Equals(description, StringComparison.Ordinal))
		{
			bb.Description = description;
			flag = true;
		}
		if (bb.IsVisualBestBet != visual)
		{
			bb.IsVisualBestBet = visual;
			flag = true;
		}
		if (flag)
		{
			bb.Update();
		}
	}

	protected void OnClickSearch(object sender, EventArgs e)
	{
		AddPromotedResult.Attributes.Add("style", "display:none");
		SelectExistingPromotedResult.Attributes.Add("style", "display:block");
		fltResultsHidden.Value = SPHttpUtility.HtmlEncode("1");
		FillExistingResults(filterTextBox.Text);
	}
}
