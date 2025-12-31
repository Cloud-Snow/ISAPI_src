using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.MobileControls;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class MobileSearchControls
{
	private string _Keyword;

	private string _Scopes;

	protected TextBox SearchBox;

	protected SelectionList ScopeList;

	public string Keyword
	{
		get
		{
			return _Keyword;
		}
		set
		{
			_Keyword = value;
		}
	}

	public string Scopes
	{
		get
		{
			return _Scopes;
		}
		set
		{
			_Scopes = value;
		}
	}

	public void Create(ControlCollection controls)
	{
		if (controls == null)
		{
			return;
		}
		SearchBox = new TextBox();
		SearchBox.ID = "sct";
		SearchBox.MaxLength = 70;
		if (!string.IsNullOrEmpty(Keyword))
		{
			SearchBox.Text = ((Keyword.Length > 70) ? Keyword.Substring(0, 70) : Keyword);
		}
		controls.Add(SearchBox);
		Command command = new Command();
		command.ID = "scb";
		command.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.MobileSearch_SearchButton);
		command.Click += SearchButton_Click;
		controls.Add(command);
		if (SPMobileUtility.SupportsTouchUserInterface(HttpContext.Current))
		{
			SearchBox.BreakAfter = false;
			controls.Add(new Label());
		}
		Label label = new Label();
		label.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.MobileSearch_ScopeLabel);
		label.BreakAfter = true;
		controls.Add(label);
		ScopeList = new SelectionList();
		ScopeList.ID = "scd";
		int selectedIndex = 0;
		ScopeList.Items.Add(new MobileListItem(SPMobileUtility.GetEllipsisString(Microsoft.Office.Server.Search.Internal.UI.MobileSearchCommon.FormatThisSite(), 60), "This Site"));
		Microsoft.Office.Server.Search.Query.ScopeCache scopeCache = Microsoft.Office.Server.Search.Query.ScopeCache.GetScopeCache(SPServiceContext.Current);
		if (scopeCache != null && scopeCache.TryGetScopeDisplayGroup(SPContext.Current.Site.ID, Microsoft.Office.Server.Search.WebControls.SearchCommon.GetSearchDropDownDisplayGroupName(SPContext.Current.Site), out var group))
		{
			bool flag = Microsoft.Office.Server.Search.Internal.UI.MobileSearchCommon.IsMySite(SPContext.Current.Web);
			foreach (ScopeInformation scope in group.Scopes)
			{
				if (ScopeList.Items.Count >= 50)
				{
					break;
				}
				if (!scope.IsReady)
				{
					continue;
				}
				ScopeList.Items.Add(new MobileListItem(SPMobileUtility.GetEllipsisString(scope.Name, 60), scope.Name));
				if (string.IsNullOrEmpty(Scopes))
				{
					if (flag && Microsoft.Office.Server.Search.Internal.UI.MobileSearchCommon.IsPeopleScope(scope))
					{
						selectedIndex = ScopeList.Items.Count - 1;
					}
				}
				else if (Scopes.Equals(scope.Name))
				{
					selectedIndex = ScopeList.Items.Count - 1;
				}
			}
		}
		ScopeList.SelectedIndex = selectedIndex;
		controls.Add(ScopeList);
	}

	protected void SearchButton_Click(object sender, EventArgs e)
	{
		string strKeyword = SearchBox.Text.Trim();
		int selectedIndex = ScopeList.SelectedIndex;
		string strScope = string.Empty;
		if (0 <= selectedIndex)
		{
			strScope = ScopeList.Items[selectedIndex].Value;
		}
		SPMobileUtility.Redirect(GetResultsUrl(strKeyword, strScope), SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}

	private static string GetResultsUrl(string strKeyword, string strScope)
	{
		string resultsUrl = Microsoft.Office.Server.Search.Internal.UI.MobileSearchCommon.GetResultsUrl(strKeyword);
		if (strScope.Equals("This Site"))
		{
			return resultsUrl + Microsoft.Office.Server.Search.Internal.UI.MobileSearchCommon.GetUrlKeyValueContextualScope("&", strScope, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.SiteUrl);
		}
		return resultsUrl + Microsoft.Office.Server.Search.Internal.UI.MobileSearchCommon.GetUrlKeyValueScopes("&", strScope);
	}
}
