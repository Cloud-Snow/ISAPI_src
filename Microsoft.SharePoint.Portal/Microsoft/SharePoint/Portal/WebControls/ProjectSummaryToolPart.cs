using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.JsonUtilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ProjectSummaryToolPart : ToolPart
{
	private class ListInfo
	{
		public string Url { get; set; }

		public string Title { get; set; }

		public string AdditionalDescriptiveText { get; set; }
	}

	private ProjectSummaryWebPart _projectSummaryWebPart;

	private List<ProjectSummaryPanelConfig> _panelConfigsWithChanges;

	private DropDownList _primaryTaskListDropDown;

	private Table _panelsTable;

	private CheckBox _showTimelineCheckBox;

	private HiddenField _listsToIncludeInLatePanel;

	private HiddenField _listsToIncludeInUpcomingPanel;

	private HiddenField _daysToIncludeInUpcomingPanel;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		ScriptLink.RegisterOnDemand(Page, "ProjectSummary.js", localizable: false);
		_projectSummaryWebPart = base.ParentToolPane.SelectedWebPart as ProjectSummaryWebPart;
		if (_projectSummaryWebPart == null)
		{
			throw new WebPartPageUserException(StringResourceManager.GetString(LocStringId.TATWebpart_ParentToolPane_Error));
		}
		_panelConfigsWithChanges = new List<ProjectSummaryPanelConfig>();
		foreach (ProjectSummaryPanelConfig panel in _projectSummaryWebPart.Info.Panels)
		{
			_panelConfigsWithChanges.Add(panel.DeepCopy());
		}
		Title = StringResourceManager.GetString(LocStringId.ProjectSummary_ToolPart_Title);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (Page.IsPostBack && !SPUtility.ValidateFormDigest())
		{
			throw new WebPartPageUserException(StringResourceManager.GetString(LocStringId.TATWebPart_InvalidCanary_Error));
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void ApplyChanges()
	{
		base.ApplyChanges();
		_projectSummaryWebPart.PrimaryTaskListUrl = _primaryTaskListDropDown.SelectedValue;
		if (_projectSummaryWebPart.Info.PrimaryTaskList != null)
		{
			_projectSummaryWebPart.ListId = _projectSummaryWebPart.Info.PrimaryTaskList.ID;
		}
		_projectSummaryWebPart.ShowTimeline = _showTimelineCheckBox.Checked;
		foreach (ProjectSummaryPanelConfig item in _panelConfigsWithChanges.OfType<ProjectSummaryPanelConfig>())
		{
			if (item.ListUrls != null)
			{
				item.ListUrls = item.ListUrls.Where((string listUrl) => !string.Equals(listUrl, _projectSummaryWebPart.PrimaryTaskListUrl, StringComparison.OrdinalIgnoreCase)).ToArray();
				UpdateSelectedListsForPanel(item);
			}
		}
		_projectSummaryWebPart.Info.Panels = _panelConfigsWithChanges;
	}

	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		CreateHiddenFieldsForLateAndUpcomingPanelConfigs();
		CreatePrimaryListDropDown();
		AddSeparator();
		CreateHeadlineConfigTable();
	}

	private void CreateHiddenFieldsForLateAndUpcomingPanelConfigs()
	{
		ProjectSummaryPanelConfig latePanelConfig = _panelConfigsWithChanges.FirstOrDefault((ProjectSummaryPanelConfig p) => p.IsLatePanel);
		ProjectSummaryPanelConfig upcomingPanelConfig = _panelConfigsWithChanges.FirstOrDefault((ProjectSummaryPanelConfig p) => !p.IsLatePanel);
		_listsToIncludeInLatePanel = new HiddenField
		{
			ID = "ListsToIncludeInLatePanel"
		};
		_listsToIncludeInUpcomingPanel = new HiddenField
		{
			ID = "ListsToIncludeInUpcomingPanel"
		};
		_daysToIncludeInUpcomingPanel = new HiddenField
		{
			ID = "DaysToIncludeInUpcomingPanel"
		};
		UpdateSelectedListsForPanel(latePanelConfig);
		UpdateSelectedListsForPanel(upcomingPanelConfig);
		_daysToIncludeInUpcomingPanel.Value = upcomingPanelConfig.DaysToSearch.ToString(CultureInfo.InvariantCulture);
		_listsToIncludeInLatePanel.ValueChanged += delegate
		{
			latePanelConfig.ListUrls = (string.IsNullOrEmpty(_listsToIncludeInLatePanel.Value) ? null : _listsToIncludeInLatePanel.Value.Split(','));
		};
		_listsToIncludeInUpcomingPanel.ValueChanged += delegate
		{
			upcomingPanelConfig.ListUrls = (string.IsNullOrEmpty(_listsToIncludeInUpcomingPanel.Value) ? null : _listsToIncludeInUpcomingPanel.Value.Split(','));
		};
		_daysToIncludeInUpcomingPanel.ValueChanged += delegate
		{
			if (!int.TryParse(_daysToIncludeInUpcomingPanel.Value, NumberStyles.Number, CultureInfo.CurrentCulture, out var result))
			{
				result = 14;
			}
			upcomingPanelConfig.DaysToSearch = result;
		};
		Controls.Add(_listsToIncludeInLatePanel);
		Controls.Add(_listsToIncludeInUpcomingPanel);
		Controls.Add(_daysToIncludeInUpcomingPanel);
	}

	private void CreatePrimaryListDropDown()
	{
		IEnumerable<SPList> allTaskLists = GetAllTaskLists();
		_primaryTaskListDropDown = new DropDownList
		{
			Width = Unit.Pixel(300)
		};
		_primaryTaskListDropDown.Items.AddRange(allTaskLists.Select((SPList list) => new ListItem(list.Title, list.RootFolder.Url)).ToArray());
		if (_projectSummaryWebPart.Info.PrimaryTaskList != null && _primaryTaskListDropDown.Items.OfType<ListItem>().Any((ListItem item) => item.Value.Equals(_projectSummaryWebPart.Info.PrimaryTaskList.RootFolder.Url, StringComparison.Ordinal)))
		{
			_primaryTaskListDropDown.SelectedValue = _projectSummaryWebPart.Info.PrimaryTaskList.RootFolder.Url;
		}
		string text = StringResourceManager.GetString(LocStringId.ProjectSummary_ToolPart_PrimaryTaskList_Title);
		string description = StringResourceManager.GetString(LocStringId.ProjectSummary_ToolPart_PrimaryTaskList_Description);
		AddLabelAndControl(text, description, _primaryTaskListDropDown);
	}

	private void CreateHeadlineConfigTable()
	{
		_panelsTable = new Table
		{
			CellSpacing = 5
		};
		_panelsTable.Rows.Add(CreatePanelHeaderRow());
		_panelsTable.Rows.Add(CreateCountDownHeadlineRow());
		_panelsTable.Rows.Add(CreateTimelineHeadlineRow());
		_panelConfigsWithChanges.ForEach(delegate(ProjectSummaryPanelConfig panelConfig)
		{
			_panelsTable.Rows.Add(CreatePanelRow(panelConfig));
		});
		string text = StringResourceManager.GetString(LocStringId.ProjectSummary_ToolPart_Headlines_Title);
		string description = StringResourceManager.GetString(LocStringId.ProjectSummary_ToolPart_Headlines_Description);
		AddLabelAndControl(text, description, _panelsTable);
	}

	private static TableRow CreatePanelHeaderRow()
	{
		TableHeaderCell tableHeaderCell = new TableHeaderCell();
		tableHeaderCell.Text = StringResourceManager.GetString(LocStringId.ProjectSummary_ToolPart_Headlines_DisplayColumn);
		TableHeaderCell cell = tableHeaderCell;
		TableHeaderCell tableHeaderCell2 = new TableHeaderCell();
		tableHeaderCell2.Text = StringResourceManager.GetString(LocStringId.ProjectSummary_ToolPart_Headlines_TitleColumn);
		tableHeaderCell2.Width = Unit.Percentage(100.0);
		tableHeaderCell2.HorizontalAlign = ((!CultureInfo.CurrentUICulture.TextInfo.IsRightToLeft) ? HorizontalAlign.Left : HorizontalAlign.Right);
		TableHeaderCell cell2 = tableHeaderCell2;
		TableHeaderCell tableHeaderCell3 = new TableHeaderCell();
		tableHeaderCell3.Text = StringResourceManager.GetString(LocStringId.ProjectSummary_ToolPart_Headlines_ModifyColumn);
		TableHeaderCell cell3 = tableHeaderCell3;
		TableRow tableRow = new TableRow();
		tableRow.Cells.Add(cell);
		tableRow.Cells.Add(cell2);
		tableRow.Cells.Add(cell3);
		return tableRow;
	}

	private static TableRow CreateCountDownHeadlineRow()
	{
		TableCell tableCell = new TableCell();
		tableCell.HorizontalAlign = HorizontalAlign.Center;
		TableCell tableCell2 = tableCell;
		CheckBox checkBox = new CheckBox();
		checkBox.Checked = true;
		checkBox.Enabled = false;
		CheckBox child = checkBox;
		tableCell2.Controls.Add(child);
		TableCell tableCell3 = new TableCell();
		tableCell3.Width = Unit.Percentage(100.0);
		tableCell3.Text = StringResourceManager.GetString(LocStringId.ProjectSummary_ToolPart_Headlines_CountDownTitle);
		TableCell cell = tableCell3;
		TableCell cell2 = new TableCell();
		TableRow tableRow = new TableRow();
		tableRow.Cells.Add(tableCell2);
		tableRow.Cells.Add(cell);
		tableRow.Cells.Add(cell2);
		return tableRow;
	}

	private TableRow CreateTimelineHeadlineRow()
	{
		TableCell tableCell = new TableCell();
		tableCell.HorizontalAlign = HorizontalAlign.Center;
		TableCell tableCell2 = tableCell;
		_showTimelineCheckBox = new CheckBox
		{
			Checked = _projectSummaryWebPart.ShowTimeline
		};
		tableCell2.Controls.Add(_showTimelineCheckBox);
		TableCell tableCell3 = new TableCell();
		tableCell3.Width = Unit.Percentage(100.0);
		tableCell3.Text = StringResourceManager.GetString(LocStringId.ProjectSummary_WebPart_TimelineTitle);
		TableCell cell = tableCell3;
		TableCell cell2 = new TableCell();
		TableRow tableRow = new TableRow();
		tableRow.Cells.Add(tableCell2);
		tableRow.Cells.Add(cell);
		tableRow.Cells.Add(cell2);
		return tableRow;
	}

	private TableRow CreatePanelRow(ProjectSummaryPanelConfig panelConfig)
	{
		TableCell tableCell = new TableCell();
		tableCell.HorizontalAlign = HorizontalAlign.Center;
		TableCell tableCell2 = tableCell;
		CheckBox enabledCheckBox = new CheckBox
		{
			Checked = panelConfig.Enabled
		};
		enabledCheckBox.CheckedChanged += delegate
		{
			panelConfig.Enabled = enabledCheckBox.Checked;
		};
		tableCell2.Controls.Add(enabledCheckBox);
		TableCell tableCell3 = new TableCell();
		tableCell3.Width = Unit.Percentage(100.0);
		tableCell3.Text = SPHttpUtility.HtmlEncode(panelConfig.Title);
		TableCell cell = tableCell3;
		TableCell tableCell4 = new TableCell();
		HyperLink hyperLink = new HyperLink();
		hyperLink.Text = StringResourceManager.GetString(LocStringId.ProjectSummary_ToolPart_Headlines_EditLink);
		hyperLink.NavigateUrl = GetEditLinkForPanel(panelConfig);
		HyperLink child = hyperLink;
		tableCell4.Controls.Add(child);
		TableRow tableRow = new TableRow();
		tableRow.Cells.Add(tableCell2);
		tableRow.Cells.Add(cell);
		tableRow.Cells.Add(tableCell4);
		return tableRow;
	}

	private IEnumerable<SPList> GetAllTaskLists()
	{
		return from list in _projectSummaryWebPart.Info.TargetWeb.Lists.OfType<SPList>()
			where list.TemplateFeatureId == ProjectSite.TaskListFeatureUid
			select list;
	}

	private string GetEditLinkForAggregatePanel(string title, string message, IEnumerable<SPList> validLists, HiddenField selectedListsField)
	{
		return GetEditLinkForAggregatePanel(title, message, validLists, selectedListsField, null);
	}

	private string GetEditLinkForAggregatePanel(string title, string message, IEnumerable<SPList> validLists, HiddenField selectedListsField, HiddenField daysToIncludeField)
	{
		IEnumerable<ListInfo> o = from list in validLists
			orderby list.Title
			select new ListInfo
			{
				Url = list.RootFolder.Url,
				Title = list.Title,
				AdditionalDescriptiveText = StringResourceManager.GetString(LocStringId.ProjectSummary_ToolPart_PrimaryTaskList_WithListTitle)
			};
		return string.Format(CultureInfo.InvariantCulture, "javascript:SP.SOD.execute('ProjectSummary.js', 'SP.UI.ProjectSummary.ShowEditAggregatePanelDialog', '{0}', '{1}', {2}, '{3}', '{4}', '{5}', '{6}');", title, HttpUtility.JavaScriptStringEncode(message), Serializer.Shared.SerializeToJson(o), _primaryTaskListDropDown.ClientID, selectedListsField.ClientID, (daysToIncludeField != null) ? daysToIncludeField.ClientID : "null", (daysToIncludeField != null) ? HttpUtility.JavaScriptStringEncode(StringResourceManager.GetString(LocStringId.ProjectSummary_ToolPart_DaysToInclude_Label)) : "null");
	}

	private string GetEditLinkForPanel(ProjectSummaryPanelConfig panelConfig)
	{
		if (panelConfig.IsLatePanel)
		{
			return GetEditLinkForAggregatePanel(StringResourceManager.GetString(LocStringId.ProjectSummary_ToolPart_EditLatePanelTitle), StringResourceManager.GetString(LocStringId.ProjectSummary_ToolPart_EditLatePanelDescription), GetAllValidLateLists(), _listsToIncludeInLatePanel);
		}
		return GetEditLinkForAggregatePanel(StringResourceManager.GetString(LocStringId.ProjectSummary_ToolPart_EditUpcomingPanelTitle), StringResourceManager.GetString(LocStringId.ProjectSummary_ToolPart_EditUpcomingPanelDescription), GetAllValidUpcomingLists(), _listsToIncludeInUpcomingPanel, _daysToIncludeInUpcomingPanel);
	}

	private IEnumerable<SPList> GetAllValidLateLists()
	{
		return from list in _projectSummaryWebPart.Info.TargetWeb.Lists.OfType<SPList>()
			where ListHasDateField(list) && list.Fields.ContainsField("PercentComplete")
			select list;
	}

	private IEnumerable<SPList> GetAllValidUpcomingLists()
	{
		return from list in _projectSummaryWebPart.Info.TargetWeb.Lists.OfType<SPList>()
			where ListHasDateField(list)
			select list;
	}

	private static bool ListHasDateField(SPList list)
	{
		return ProjectSummaryPanelInfo.SupportedDateFields.Any((string fieldName) => list.Fields.ContainsField(fieldName));
	}

	private void UpdateSelectedListsForPanel(ProjectSummaryPanelConfig panelConfig)
	{
		HiddenField hiddenField = (panelConfig.IsLatePanel ? _listsToIncludeInLatePanel : _listsToIncludeInUpcomingPanel);
		hiddenField.Value = ((panelConfig != null && panelConfig.ListUrls != null && panelConfig.ListUrls.Length != 0) ? SPHttpUtility.HtmlEncode(panelConfig.ListUrls.Aggregate((string combined, string current) => combined + "," + current)) : string.Empty);
	}

	private void AddLabelAndControl(string text, string description, WebControl control)
	{
		Label label = new Label();
		label.Text = SPHttpUtility.HtmlEncode(text);
		label.ToolTip = SPHttpUtility.HtmlEncode(description);
		label.CssClass = "UserSectionHead";
		Label child = label;
		Panel panel = new Panel();
		panel.CssClass = "UserSectionBody";
		Panel panel2 = panel;
		Panel panel3 = new Panel();
		panel3.CssClass = "UserControlGroup";
		Panel panel4 = panel3;
		control.ToolTip = SPHttpUtility.HtmlEncode(description);
		panel4.Controls.Add(control);
		panel2.Controls.Add(panel4);
		Controls.Add(child);
		Controls.Add(panel2);
	}

	private void AddSeparator()
	{
		Controls.Add(new Panel
		{
			CssClass = "UserDottedLine"
		});
	}
}
