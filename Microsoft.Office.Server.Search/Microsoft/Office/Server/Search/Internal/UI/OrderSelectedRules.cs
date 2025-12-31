using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Permissions;
using System.Text;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query.Rules;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class OrderSelectedRules : SearchObjectAdminPageBase, IPostBackEventHandler
{
	internal enum DialogMode
	{
		Get,
		FirstPost,
		SubsequentPost
	}

	protected RadioButton addToNewGroup;

	protected RadioButton addToExistingGroup;

	protected RadioButton removeFromGroup;

	protected TextBox newGroupName;

	protected DropDownList existingGroupList;

	protected HiddenField selectedRules;

	protected PageLevelError pageLevelError;

	private QueryRuleManager queryRuleManager;

	private QueryRuleCollection _QueryRulesInCurrentLevel;

	private QueryRuleGroupCollection _QueryRuleGroupsInCurrentLevel;

	private bool _IsInitialized;

	private DialogMode _DialogMode;

	private QueryRuleManager QueryRuleManager
	{
		get
		{
			if (queryRuleManager == null)
			{
				if (_PageLevel == SearchObjectLevel.Ssa)
				{
					queryRuleManager = new QueryRuleManager(_SearchApplication as SearchServiceApplication);
				}
				else
				{
					queryRuleManager = new QueryRuleManager(_SearchApplication as SearchServiceApplicationProxy);
				}
			}
			return queryRuleManager;
		}
		set
		{
			queryRuleManager = value;
		}
	}

	private List<Guid> SelectedRuleIds { get; set; }

	private QueryRuleCollection QueryRulesInCurrentLevel
	{
		get
		{
			if (_QueryRulesInCurrentLevel == null)
			{
				SearchObjectFilter searchObjectFilter = new SearchObjectFilter(_PageOwner);
				searchObjectFilter.IncludeHigherLevel = false;
				_QueryRulesInCurrentLevel = QueryRuleManager.GetQueryRules(searchObjectFilter);
			}
			return _QueryRulesInCurrentLevel;
		}
	}

	private QueryRuleGroupCollection QueryRuleGroupsInCurrentLevel
	{
		get
		{
			if (_QueryRuleGroupsInCurrentLevel == null)
			{
				SearchObjectFilter searchObjectFilter = new SearchObjectFilter(_PageOwner);
				searchObjectFilter.IncludeHigherLevel = false;
				_QueryRuleGroupsInCurrentLevel = QueryRuleManager.GetQueryRuleGroups(searchObjectFilter);
			}
			return _QueryRuleGroupsInCurrentLevel;
		}
	}

	public OrderSelectedRules()
	{
		SelectedRuleIds = new List<Guid>();
	}

	protected override void OnLoad(EventArgs e)
	{
		try
		{
			EnsureInitialized();
			if (!base.IsPostBack)
			{
				base.OnLoad(e);
				return;
			}
			if (string.IsNullOrEmpty(selectedRules.Value))
			{
				base.OnLoad(e);
				return;
			}
			string[] array = selectedRules.Value.Split(new char[1] { ',' }, StringSplitOptions.RemoveEmptyEntries);
			string[] array2 = array;
			foreach (string input in array2)
			{
				if (Guid.TryParse(input, out var result) && result != Guid.Empty)
				{
					SelectedRuleIds.Add(result);
				}
			}
			base.OnLoad(e);
		}
		catch (UnauthorizedAccessException ex)
		{
			SPUtility.HandleAccessDenied(ex);
		}
	}

	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		EnsureInitialized();
		SearchObjectFilter searchObjectFilter = new SearchObjectFilter(_PageOwner);
		searchObjectFilter.IncludeHigherLevel = false;
		if (addToExistingGroup != null && existingGroupList != null && existingGroupList.Items.Count <= 0)
		{
			ListItem[] groupNamesAsListItems = Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.GetGroupNamesAsListItems(searchObjectFilter, QueryRuleManager);
			if (groupNamesAsListItems.Length <= 0)
			{
				addToExistingGroup.Enabled = false;
				existingGroupList.Enabled = false;
			}
			else
			{
				existingGroupList.Items.AddRange(groupNamesAsListItems);
			}
		}
		if (addToNewGroup != null)
		{
			addToNewGroup.InputAttributes.Add("onclick", "SetControlStateOnSelection('" + SPHttpUtility.EcmaScriptStringLiteralEncode(addToNewGroup.ClientID) + "');");
		}
		if (addToExistingGroup != null)
		{
			addToExistingGroup.InputAttributes.Add("onclick", "SetControlStateOnSelection('" + SPHttpUtility.EcmaScriptStringLiteralEncode(addToExistingGroup.ClientID) + "');");
		}
		if (removeFromGroup != null)
		{
			removeFromGroup.InputAttributes.Add("onclick", "SetControlStateOnSelection('" + SPHttpUtility.EcmaScriptStringLiteralEncode(removeFromGroup.ClientID) + "');");
		}
	}

	private bool ShouldEnableRemoveFromGroup()
	{
		if (SelectedRuleIds == null || SelectedRuleIds.Count == 0)
		{
			return false;
		}
		QueryRuleCollection rules = QueryRulesInCurrentLevel;
		if (rules == null)
		{
			return false;
		}
		return SelectedRuleIds.Any((Guid ruleId) => rules[ruleId].GroupId.HasValue);
	}

	private void AddScriptToThePage()
	{
		string key = "OrderSelectdRulessHandler.ScriptActions";
		string script = "\r\nfunction SetControlStateOnSelection(selCtrlId)\r\n{\r\n   var rbNewGrpId = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(addToNewGroup.ClientID) + "';\r\n   var tbNewGrpId = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(newGroupName.ClientID) + "';\r\n   var rbRemFrmGrpId = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(removeFromGroup.ClientID) + "';\r\n   var rbExistGrpId ='" + (addToExistingGroup.Enabled ? SPHttpUtility.EcmaScriptStringLiteralEncode(addToExistingGroup.ClientID) : string.Empty) + "';\r\n   var ddlExistGrpId ='" + (existingGroupList.Enabled ? SPHttpUtility.EcmaScriptStringLiteralEncode(existingGroupList.ClientID) : string.Empty) + "';\r\n   \r\n   if (selCtrlId == null || selCtrlId == '')\r\n     return;\r\n\r\n   if (selCtrlId == rbNewGrpId)\r\n   {\r\n       var tbNewGrp = document.getElementById(tbNewGrpId);\r\n       tbNewGrp.removeAttribute('disabled');\r\n       if (ddlExistGrpId != '')\r\n       {\r\n          var ddlExistGrp = document.getElementById(ddlExistGrpId);\r\n          ddlExistGrp.setAttribute('disabled', 'disabled');\r\n       }\r\n       return;\r\n   }\r\n   else if (selCtrlId == rbRemFrmGrpId)\r\n   {\r\n       var tbNewGrp = document.getElementById(tbNewGrpId);\r\n       tbNewGrp.setAttribute('disabled', 'disabled');\r\n       if (ddlExistGrpId != '')\r\n       {\r\n          var ddlExistGrp = document.getElementById(ddlExistGrpId);\r\n          ddlExistGrp.setAttribute('disabled', 'disabled');\r\n       }\r\n       return;\r\n   }\r\n   else if (selCtrlId == rbExistGrpId)\r\n   {\r\n       var ddlExistGrp = document.getElementById(ddlExistGrpId);\r\n       ddlExistGrp.removeAttribute('disabled');\r\n       var tbNewGrp = document.getElementById(tbNewGrpId);\r\n       tbNewGrp.setAttribute('disabled', 'disabled');\r\n   }\r\n}\r\n";
		SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), key, script);
	}

	private void DisplayError(string message)
	{
		pageLevelError.ErrorText = message;
	}

	protected override void OnPreRender(EventArgs e)
	{
		if (removeFromGroup != null)
		{
			removeFromGroup.Enabled = ShouldEnableRemoveFromGroup();
		}
		AddScriptToThePage();
		base.OnPreRender(e);
	}

	protected override void Render(HtmlTextWriter writer)
	{
		EnsureInitialized();
		if (!Page.IsPostBack)
		{
			RenderPostBackScript();
			base.Render(writer);
			return;
		}
		if (SelectedRuleIds.Count <= 0)
		{
			DisplayError(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ListQueryRules_NoQueryRulesSelected_Text));
		}
		base.Render(writer);
	}

	protected void OnOk(object sender, EventArgs e)
	{
		if (SelectedRuleIds.Count <= 0)
		{
			DisplayError(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ListQueryRules_NoQueryRulesSelected_Text));
			return;
		}
		try
		{
			SearchObjectFilter searchObjectFilter = new SearchObjectFilter(_PageOwner);
			searchObjectFilter.IncludeHigherLevel = false;
			if (addToNewGroup.Checked)
			{
				if (string.IsNullOrEmpty(newGroupName.Text))
				{
					DisplayError(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.OrderSelectedRules_EmptyGroupName_Text));
					return;
				}
				Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.AddSelectedQueryRulesToNewGroup(SelectedRuleIds, QueryRuleManager, QueryRulesInCurrentLevel, QueryRuleGroupsInCurrentLevel, newGroupName.Text, searchObjectFilter);
			}
			else if (addToExistingGroup.Checked && !string.IsNullOrEmpty(existingGroupList.SelectedValue))
			{
				Guid result = Guid.Empty;
				Guid.TryParse(existingGroupList.SelectedValue, out result);
				Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.AddSelectedQueryRulesToExistingGroup(SelectedRuleIds, QueryRuleManager, QueryRulesInCurrentLevel, QueryRuleGroupsInCurrentLevel, result, searchObjectFilter);
			}
			else if (removeFromGroup.Checked)
			{
				Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.RemoveSelectedQueryRulesFromCurrentGroup(SelectedRuleIds, QueryRuleManager, QueryRulesInCurrentLevel, QueryRuleGroupsInCurrentLevel, searchObjectFilter);
			}
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("<script type='text/javascript'>");
			stringBuilder.Append("window.frameElement.commonModalDialogClose(1, null);");
			stringBuilder.Append("</script>");
			Context.Response.Write(stringBuilder);
			Context.Response.Flush();
			Context.Response.End();
		}
		catch (Exception ex)
		{
			DisplayError(ex.Message);
		}
	}

	private void EnsureInitialized()
	{
		if (!_IsInitialized)
		{
			if (_DialogMode == DialogMode.Get && base.IsPostBack)
			{
				_DialogMode = DialogMode.SubsequentPost;
			}
			_IsInitialized = true;
		}
	}

	private void RenderPostBackScript()
	{
		string script = "\r\nfunction postBackSelectedRules() {\r\n    var selectedRuleIds = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(selectedRules.ClientID) + "');\r\n    if (selectedRuleIds != null)\r\n       selectedRuleIds.value = window.frameElement.dialogArgs[0];\r\n    " + Page.ClientScript.GetPostBackEventReference(this, DialogMode.FirstPost.ToString()) + ";\r\n}\r\nif (_spBodyOnLoadFunctionNames != null && _spBodyOnLoadFunctionNames != 'undefined')\r\n   _spBodyOnLoadFunctionNames.push('postBackSelectedRules');\r\n\r\n";
		SPPageContentManager.RegisterStartupScript(Page, GetType(), "PostBackScript", script);
	}

	public void RaisePostBackEvent(string eventArgument)
	{
		if (!Enum.TryParse<DialogMode>(eventArgument, out _DialogMode))
		{
			_DialogMode = DialogMode.SubsequentPost;
		}
	}
}
