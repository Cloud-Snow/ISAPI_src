using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.AnalysisServices.AdomdClient;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class KPIListEditorPart : EditorPart
{
	private Table ToolPaneTable;

	private MessagePanel messagePanel;

	private DropDownList IconSetDropDown;

	private AssetUrlSelector KpiListPicker;

	private CheckBox ShowOnlyProblemsCheckBox;

	private CheckBox AlwaysFullToolBarCheckBox;

	private CheckBox HideToolbarCheckBox;

	private CheckBox showOnlyStatusIconCheckBox;

	private CheckBox displayMultipleIndicatorsCheckBox;

	private DropDownList kpisDropDown;

	private DropDownList columnsDropDown;

	private DropDownList hierarchyDropDown;

	private Label kpiDropDownLabel;

	private Label columnDropDownLabel;

	private Label hierarchyDropDownLabel;

	private Label membersToDisplayLabel;

	private PlaceHolder membersPlaceHolder;

	private AnalysisServicesFilterValuesPicker asPicker;

	private SpListFilterValuesPicker spPicker;

	private SPContentTypeId SharePointKpiCTID = new SPContentTypeId("0x00A7470EADF4194e2e9ED1031B61DA088402");

	private SPContentTypeId ASKpiCTID = new SPContentTypeId("0x00A7470EADF4194e2e9ED1031B61DA088404");

	private SPList currentKPIList;

	private SPListItem selectedKPIItem;

	private CubeDef selectedCube;

	private Dimension selectedDimension;

	private SPList CurrentKPIList
	{
		get
		{
			if (currentKPIList == null)
			{
				try
				{
					if (KpiListPicker.AssetUrl != AssociatedWebPart.ListURL)
					{
						using SPSite sPSite = new SPSite(KPIHelper.GetAsAbsoluteUrl(KpiListPicker.AssetUrl));
						using SPWeb web = sPSite.OpenWeb();
						string asAbsoluteUrl = KPIHelper.GetAsAbsoluteUrl(KpiListPicker.AssetUrl);
						currentKPIList = KPIHelper.GetKpiList(web, asAbsoluteUrl);
					}
					else
					{
						currentKPIList = AssociatedWebPart.KpiList;
					}
				}
				catch (SPException ex)
				{
					ULS.SendTraceTag(930115895u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "We can't get the KPI list from the webpart.  Exception {0}", ex.Message);
					currentKPIList = null;
					return currentKPIList;
				}
				catch (UnauthorizedAccessException)
				{
					ULS.SendTraceTag(1681221731u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "No permission on List Url: {0}.", KpiListPicker.AssetUrl);
					return currentKPIList;
				}
			}
			return currentKPIList;
		}
	}

	private SPListItem SelectedKPIItem
	{
		get
		{
			if (selectedKPIItem == null)
			{
				if (CurrentKPIList == null)
				{
					return null;
				}
				if (string.IsNullOrEmpty(kpisDropDown.SelectedValue))
				{
					return null;
				}
				string selectedValue = kpisDropDown.SelectedValue;
				try
				{
					selectedKPIItem = currentKPIList.GetItemById(Convert.ToInt32(selectedValue, CultureInfo.InvariantCulture));
				}
				catch (SPException ex)
				{
					ULS.SendTraceTag(947206251u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "We can't get the KPI list from the webpart. {0}", ex.ToString());
					selectedKPIItem = null;
				}
				catch (ArgumentException ex2)
				{
					ULS.SendTraceTag(947206252u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "We can't get the KPI list from the webpart, probably because the item ID is invalid. ItemID: {0}. {1}", selectedValue, ex2.ToString());
					selectedKPIItem = null;
				}
			}
			return selectedKPIItem;
		}
	}

	private CubeDef SelectedCube
	{
		get
		{
			if (selectedCube == null && SelectedKPIItem != null)
			{
				EnsureChildControls();
				string urlFromProperty = KPIHelper.GetUrlFromProperty(SelectedKPIItem, new Guid("A9EA6E2D-BC5C-4ccc-BAD8-8DDFE519710F"));
				if (!string.IsNullOrEmpty(urlFromProperty))
				{
					try
					{
						KPIHelper.OpenConnectionAndCube(KPIHelper.GetODCData(urlFromProperty), out var _, out selectedCube);
					}
					catch
					{
						selectedCube = null;
					}
				}
			}
			return selectedCube;
		}
	}

	private Dimension SelectedDimension
	{
		get
		{
			if (selectedDimension == null && SelectedKPIItem != null && ((SPContentTypeId)SelectedKPIItem["ContentTypeId"]).IsChildOf(ASKpiCTID))
			{
				CubeDef cubeDef = SelectedCube;
				if (cubeDef != null)
				{
					EnsureChildControls();
					string selectedValue = columnsDropDown.SelectedValue;
					if (!string.IsNullOrEmpty(selectedValue))
					{
						selectedDimension = cubeDef.Dimensions.Find(selectedValue);
					}
				}
			}
			return selectedDimension;
		}
	}

	private string SelectedColumn => columnsDropDown.SelectedValue;

	private string SelectedHierarchy => hierarchyDropDown.SelectedValue;

	private KPIListWebPart AssociatedWebPart => (KPIListWebPart)base.WebPartToEdit;

	public KPIListEditorPart()
	{
		Title = StringResourceManager.GetString(LocStringId.KpiListToolPart_Title_Text);
	}

	public override void SyncChanges()
	{
		EnsureChildControls();
		if (string.IsNullOrEmpty(AssociatedWebPart.ListURL))
		{
			KpiListPicker.DefaultOpenLocationUrl = SPControl.GetContextWeb(Context).Url;
		}
		else
		{
			KpiListPicker.DefaultOpenLocationUrl = AssociatedWebPart.ListURL;
			KpiListPicker.AssetUrl = AssociatedWebPart.ListURL;
		}
		if (IconSetDropDown.Items.FindByValue(AssociatedWebPart.IconPrefix) != null)
		{
			IconSetDropDown.SelectedValue = AssociatedWebPart.IconPrefix;
		}
		showOnlyStatusIconCheckBox.Checked = AssociatedWebPart.ShowOnlyStatusIcon;
		ShowOnlyProblemsCheckBox.Checked = AssociatedWebPart.ShowOnlyProblems;
		HideToolbarCheckBox.Checked = AssociatedWebPart.ToolbarHidden;
		AlwaysFullToolBarCheckBox.Checked = AssociatedWebPart.AlwaysShowFullToolbar;
		displayMultipleIndicatorsCheckBox.Checked = AssociatedWebPart.DisplayMultipleColumns;
		SetMultiColumnFilterControls();
	}

	public override bool ApplyChanges()
	{
		EnsureChildControls();
		string assetUrl = KpiListPicker.AssetUrl;
		if (!KPIHelper.GetIsKpiList(assetUrl))
		{
			messagePanel.AddMessage(MessageKind.Error, StringResourceManager.GetString(LocStringId.KpiListToolPart_MustBeKpiList_Error_Text));
			return false;
		}
		if (displayMultipleIndicatorsCheckBox.Checked)
		{
			if (SelectedKPIItem == null)
			{
				messagePanel.AddMessage(MessageKind.Error, StringResourceManager.GetString(LocStringId.KpiListToolPart_MultiColumn_KPI_MissingError_Text));
				return false;
			}
			if (string.IsNullOrEmpty(SelectedColumn) || SelectedColumn == Guid.Empty.ToString("D"))
			{
				messagePanel.AddMessage(MessageKind.Error, StringResourceManager.GetString(LocStringId.KpiListToolPart_MultiColumn_Column_MissingError_Text));
				return false;
			}
			SPContentTypeId sPContentTypeId = (SPContentTypeId)SelectedKPIItem["ContentTypeId"];
			if (sPContentTypeId.IsChildOf(ASKpiCTID))
			{
				if (string.IsNullOrEmpty(SelectedHierarchy))
				{
					messagePanel.AddMessage(MessageKind.Error, StringResourceManager.GetString(LocStringId.KpiListToolPart_MultiColumn_Hierarchy_MissingError_Text));
					return false;
				}
				if (asPicker.SelectedItems.Count == 0)
				{
					configurAsPicker(lookForPrevious: false);
					messagePanel.AddMessage(MessageKind.Error, StringResourceManager.GetString(LocStringId.KpiListToolPart_MultiColumn_Members_MissingError_Text));
					return false;
				}
			}
			else if (sPContentTypeId.IsChildOf(SharePointKpiCTID) && spPicker.SelectedItems.Count == 0)
			{
				configurSpPicker(lookForPrevious: false);
				messagePanel.AddMessage(MessageKind.Error, StringResourceManager.GetString(LocStringId.KpiListToolPart_MultiColumn_Members_MissingError_Text));
				return false;
			}
		}
		AssociatedWebPart.ListURL = assetUrl;
		AssociatedWebPart.IconPrefix = IconSetDropDown.SelectedValue;
		if (AssociatedWebPart.ShowOnlyProblems != ShowOnlyProblemsCheckBox.Checked)
		{
			ViewState.Remove("ShowOnlyProblems");
		}
		AssociatedWebPart.ShowOnlyProblems = ShowOnlyProblemsCheckBox.Checked;
		AssociatedWebPart.ToolbarHidden = HideToolbarCheckBox.Checked;
		AssociatedWebPart.AlwaysShowFullToolbar = AlwaysFullToolBarCheckBox.Checked;
		AssociatedWebPart.ShowOnlyStatusIcon = showOnlyStatusIconCheckBox.Checked;
		if (displayMultipleIndicatorsCheckBox.Checked)
		{
			SPContentTypeId sPContentTypeId2 = (SPContentTypeId)SelectedKPIItem["ContentTypeId"];
			AssociatedWebPart.DisplayMultipleColumns = true;
			AssociatedWebPart.MultipleColumnsKpiId = SelectedKPIItem.ID.ToString(CultureInfo.InvariantCulture);
			AssociatedWebPart.MultipleColumnsColumnName = SelectedColumn;
			if (sPContentTypeId2.IsChildOf(ASKpiCTID))
			{
				AssociatedWebPart.MultipleColumnsHierarchyName = SelectedHierarchy;
				copyICollection(asPicker.SelectedItems, AssociatedWebPart.MultipleColumnsMembers);
				configurAsPicker(lookForPrevious: true);
			}
			else if (sPContentTypeId2.IsChildOf(SharePointKpiCTID))
			{
				AssociatedWebPart.MultipleColumnsHierarchyName = "";
				copyICollection(spPicker.SelectedItems, AssociatedWebPart.MultipleColumnsMembers);
				configurSpPicker(lookForPrevious: true);
			}
		}
		else
		{
			AssociatedWebPart.DisplayMultipleColumns = false;
			AssociatedWebPart.MultipleColumnsKpiId = "";
			AssociatedWebPart.MultipleColumnsColumnName = "";
			AssociatedWebPart.MultipleColumnsHierarchyName = "";
			AssociatedWebPart.MultipleColumnsMembers.Clear();
		}
		return true;
	}

	protected override void CreateChildControls()
	{
		messagePanel = new MessagePanel();
		Controls.Add(messagePanel);
		ToolPaneTable = new Table();
		ToolPaneTable.CellSpacing = 0;
		ToolPaneTable.Attributes.Add("style", "border-width:0px;width:100%;border-collapse:collapse;");
		AddListUrlTextBox();
		AddChangeIconDropDown();
		AddShowOnlyStatusIconCheckBox();
		AddShowOnlyProblemsCheckBox();
		AddHideToolbarCheckBox();
		AddAlwaysFullToolbarCheckBox();
		AddDisplayMultipleIndicatorsColumns();
		AddKpisDropDownControl();
		AddColumnsDropDownControl();
		AddHierarchyDropDownControl();
		AddMembersToDisplay();
		Controls.Add(ToolPaneTable);
		base.CreateChildControls();
	}

	protected override void OnPreRender(EventArgs e)
	{
		if (displayMultipleIndicatorsCheckBox.Checked)
		{
			if (SelectedKPIItem != null && ((SPContentTypeId)SelectedKPIItem["ContentTypeId"]).IsChildOf(SharePointKpiCTID))
			{
				if (membersPlaceHolder.Controls.Contains(asPicker))
				{
					membersPlaceHolder.Controls.Remove(asPicker);
				}
			}
			else if (membersPlaceHolder.Controls.Contains(spPicker))
			{
				membersPlaceHolder.Controls.Remove(spPicker);
			}
		}
		else
		{
			membersPlaceHolder.Controls.Remove(spPicker);
			asPicker.Enabled = false;
		}
		base.OnPreRender(e);
	}

	protected void AddChangeIconDropDown()
	{
		IconSetDropDown = new DropDownList();
		KPIHelper.PopulateIconDropDown(IconSetDropDown);
		addToolPaneControl(StringResourceManager.GetString(LocStringId.KpiListToolPart_ChangeIconOption_Text), IconSetDropDown, insertDottedLine: false);
	}

	protected void AddListUrlTextBox()
	{
		KpiListPicker = new AssetUrlSelector();
		KpiListPicker.ButtonType = ButtonType.Image;
		KpiListPicker.ID = "KLTPKpiListTextBox";
		KpiListPicker.AutoPostBack = true;
		KpiListPicker.AssetUrlChanged += KpiListPicker_AssetUrlChanged;
		addToolPaneControl(StringResourceManager.GetString(LocStringId.KpiListToolPart_KpiList_Text), KpiListPicker, insertDottedLine: false);
	}

	protected void AddShowOnlyProblemsCheckBox()
	{
		ShowOnlyProblemsCheckBox = new CheckBox();
		ShowOnlyProblemsCheckBox.ID = "KLTPShowOnlyProblemsCheckBox";
		ShowOnlyProblemsCheckBox.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.KpiListToolPart_ShowOnlyProblems_Text));
		addToolPaneControl("", ShowOnlyProblemsCheckBox, insertDottedLine: false);
	}

	protected void AddShowOnlyStatusIconCheckBox()
	{
		showOnlyStatusIconCheckBox = new CheckBox();
		showOnlyStatusIconCheckBox.ID = "ShowOnlyStatusIcon";
		showOnlyStatusIconCheckBox.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.KpiListToolPart_ShowOnlyStatusIcon_Text));
		addToolPaneControl("", showOnlyStatusIconCheckBox, insertDottedLine: false);
	}

	protected void AddHideToolbarCheckBox()
	{
		HideToolbarCheckBox = new CheckBox();
		HideToolbarCheckBox.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.KpiListToolPart_HideToolbar_Text));
		addToolPaneControl("", HideToolbarCheckBox, insertDottedLine: false);
	}

	protected void AddAlwaysFullToolbarCheckBox()
	{
		AlwaysFullToolBarCheckBox = new CheckBox();
		AlwaysFullToolBarCheckBox.ID = "KLTPAlwaysFullToolbarCheckBox";
		AlwaysFullToolBarCheckBox.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.KpiListToolPart_AlwaysFullToolbar_Text));
		addToolPaneControl("", AlwaysFullToolBarCheckBox, insertDottedLine: true);
	}

	protected void AddDisplayMultipleIndicatorsColumns()
	{
		displayMultipleIndicatorsCheckBox = new CheckBox();
		displayMultipleIndicatorsCheckBox.ID = "DisplayMultipleColumn";
		displayMultipleIndicatorsCheckBox.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.KpiListToolPart_DisplayMultipleIndicatorsColumn_Text));
		displayMultipleIndicatorsCheckBox.AutoPostBack = true;
		displayMultipleIndicatorsCheckBox.CheckedChanged += displayMultipleIndicatorsCheckBox_CheckedChanged;
		displayMultipleIndicatorsCheckBox.Enabled = false;
		addToolPaneControl("", displayMultipleIndicatorsCheckBox, insertDottedLine: false);
	}

	protected void AddKpisDropDownControl()
	{
		kpisDropDown = new DropDownList();
		kpisDropDown.ID = "KpisDropDown";
		kpisDropDown.AutoPostBack = true;
		kpisDropDown.Width = Unit.Pixel(176);
		kpisDropDown.SelectedIndexChanged += kpisDropDown_SelectedIndexChanged;
		kpiDropDownLabel = new Label();
		kpiDropDownLabel.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.KpiListToolPart_KPI_Text));
		addToolPaneControl(kpiDropDownLabel, kpisDropDown, insertDottedLine: false);
	}

	protected void AddColumnsDropDownControl()
	{
		columnsDropDown = new DropDownList();
		columnsDropDown.ID = "ColumnsDropDown";
		columnsDropDown.Width = Unit.Pixel(176);
		columnsDropDown.AutoPostBack = true;
		columnsDropDown.SelectedIndexChanged += columnsDropDown_SelectedIndexChanged;
		columnDropDownLabel = new Label();
		columnDropDownLabel.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.KpiListToolPart_ColumnOrDimension_Text));
		addToolPaneControl(columnDropDownLabel, columnsDropDown, insertDottedLine: false);
	}

	protected void AddHierarchyDropDownControl()
	{
		hierarchyDropDown = new DropDownList();
		hierarchyDropDown.ID = "HierarchyDropDown";
		hierarchyDropDown.AutoPostBack = true;
		hierarchyDropDown.Width = Unit.Pixel(176);
		hierarchyDropDown.SelectedIndexChanged += hierarchyDropDown_SelectedIndexChanged;
		hierarchyDropDownLabel = new Label();
		hierarchyDropDownLabel.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.KpiListToolPart_Hierarchy_Text));
		addToolPaneControl(hierarchyDropDownLabel, hierarchyDropDown, insertDottedLine: false);
	}

	protected void AddMembersToDisplay()
	{
		asPicker = new AnalysisServicesFilterValuesPicker();
		asPicker.ID = "AsPicker";
		asPicker.Width = Unit.Pixel(176);
		asPicker.Enabled = false;
		spPicker = new SpListFilterValuesPicker();
		spPicker.ID = "SpPicker";
		spPicker.Width = Unit.Pixel(176);
		spPicker.Enabled = false;
		membersPlaceHolder = new PlaceHolder();
		membersPlaceHolder.Controls.Add(asPicker);
		membersPlaceHolder.Controls.Add(spPicker);
		membersToDisplayLabel = new Label();
		membersToDisplayLabel.Enabled = false;
		membersToDisplayLabel.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.KpiListToolPart_MembersToDisplay_Text));
		addToolPaneControl(membersToDisplayLabel, membersPlaceHolder, insertDottedLine: false);
	}

	protected void PopulateMultiColumnControls()
	{
		EnsureChildControls();
		kpisDropDown.Items.Clear();
		kpisDropDown.Enabled = true;
		kpiDropDownLabel.Enabled = true;
		if (CurrentKPIList != null)
		{
			KPIHelper.PopulateSetOfKPIForFiltering(CurrentKPIList, kpisDropDown);
		}
		string multipleColumnsKpiId = AssociatedWebPart.MultipleColumnsKpiId;
		if (!string.IsNullOrEmpty(multipleColumnsKpiId) && kpisDropDown.Items.FindByValue(multipleColumnsKpiId) != null)
		{
			kpisDropDown.SelectedValue = multipleColumnsKpiId;
		}
		if (SelectedKPIItem != null)
		{
			PopulateColumnsDropDown(lookForPrevious: true);
		}
	}

	protected void PopulateColumnsDropDown(bool lookForPrevious)
	{
		EnsureChildControls();
		columnsDropDown.Items.Clear();
		columnsDropDown.Enabled = true;
		columnDropDownLabel.Enabled = true;
		if (SelectedKPIItem != null)
		{
			columnsDropDown.Items.Add(new ListItem(string.Empty));
			KPIHelper.PopulateDimensionColumnDropdown(SelectedKPIItem, columnsDropDown);
		}
		if (lookForPrevious)
		{
			string multipleColumnsColumnName = AssociatedWebPart.MultipleColumnsColumnName;
			if (!string.IsNullOrEmpty(multipleColumnsColumnName) && multipleColumnsColumnName != Guid.Empty.ToString("D") && columnsDropDown.Items.FindByValue(multipleColumnsColumnName) != null)
			{
				columnsDropDown.SelectedValue = multipleColumnsColumnName;
			}
		}
		if (!string.IsNullOrEmpty(SelectedColumn) && SelectedColumn != Guid.Empty.ToString("D"))
		{
			if (((SPContentTypeId)SelectedKPIItem["ContentTypeId"]).IsChildOf(ASKpiCTID))
			{
				PopulateHierarchiesDropDown(lookForPrevious: true);
				return;
			}
			configurSpPicker(lookForPrevious: true);
			hierarchyDropDown.Enabled = false;
			hierarchyDropDownLabel.Enabled = false;
		}
	}

	protected void PopulateHierarchiesDropDown(bool lookForPrevious)
	{
		EnsureChildControls();
		hierarchyDropDown.Items.Clear();
		hierarchyDropDown.Enabled = true;
		hierarchyDropDownLabel.Enabled = true;
		if (SelectedDimension == null)
		{
			return;
		}
		KPIHelper.PopulateHierarchiesDropdown(SelectedDimension, hierarchyDropDown);
		if (lookForPrevious)
		{
			string multipleColumnsHierarchyName = AssociatedWebPart.MultipleColumnsHierarchyName;
			if (!string.IsNullOrEmpty(multipleColumnsHierarchyName) && hierarchyDropDown.Items.FindByValue(multipleColumnsHierarchyName) != null)
			{
				hierarchyDropDown.SelectedValue = multipleColumnsHierarchyName;
			}
		}
		if (!string.IsNullOrEmpty(SelectedHierarchy))
		{
			configurAsPicker(lookForPrevious: true);
		}
	}

	private void KpiListPicker_AssetUrlChanged(object sender, EventArgs e)
	{
		try
		{
			using SPSite sPSite = new SPSite(KPIHelper.GetAsAbsoluteUrl(KpiListPicker.AssetUrl));
			using SPWeb web = sPSite.OpenWeb();
			string asAbsoluteUrl = KPIHelper.GetAsAbsoluteUrl(KpiListPicker.AssetUrl);
			currentKPIList = KPIHelper.GetKpiList(web, asAbsoluteUrl);
			displayMultipleIndicatorsCheckBox.Checked = false;
			displayMultipleIndicatorsCheckBox.Enabled = false;
			SetMultiColumnFilterControls();
		}
		catch (FileNotFoundException)
		{
			displayMultipleIndicatorsCheckBox.Checked = false;
			displayMultipleIndicatorsCheckBox.Enabled = false;
			messagePanel.AddMessage(MessageKind.Error, StringResourceManager.GetString(LocStringId.KpiListToolPart_MustBeKpiList_Error_Text));
		}
	}

	private void addToolPaneControl(string label, Control newControl, bool insertDottedLine)
	{
		Label label2 = new Label();
		label2.Text = SPHttpUtility.HtmlEncode(label);
		addToolPaneControl(label2, newControl, insertDottedLine);
	}

	private void addToolPaneControl(Label label, Control newControl, bool insertDottedLine)
	{
		TableRow tableRow = new TableRow();
		TableCell tableCell = new TableCell();
		tableCell.Controls.Add(new LiteralControl("<div class=\"UserSectionHead\">"));
		tableCell.Controls.Add(label);
		tableCell.Controls.Add(new LiteralControl("</div>"));
		tableCell.Controls.Add(new LiteralControl("<div class=\"UserSectionBody\"><div class=\"UserControlGroup\"><nobr>"));
		tableCell.Controls.Add(newControl);
		tableCell.Controls.Add(new LiteralControl("</nobr></div></div>"));
		if (insertDottedLine)
		{
			tableCell.Controls.Add(new LiteralControl("<div style='width:100%' class='UserDottedLine'></div>"));
		}
		tableRow.Cells.Add(tableCell);
		ToolPaneTable.Rows.Add(tableRow);
	}

	private void resetAndDisableDropDowns()
	{
		kpisDropDown.Items.Clear();
		columnsDropDown.Items.Clear();
		hierarchyDropDown.Items.Clear();
		asPicker.SelectedItems.Clear();
		spPicker.SelectedItems.Clear();
		kpisDropDown.Enabled = false;
		kpiDropDownLabel.Enabled = false;
		columnsDropDown.Enabled = false;
		columnDropDownLabel.Enabled = false;
		hierarchyDropDown.Enabled = false;
		hierarchyDropDownLabel.Enabled = false;
		membersToDisplayLabel.Enabled = false;
		asPicker.Enabled = false;
		spPicker.Enabled = false;
	}

	private void kpisDropDown_SelectedIndexChanged(object sender, EventArgs e)
	{
		if (SelectedKPIItem != null)
		{
			PopulateColumnsDropDown(lookForPrevious: false);
		}
		else
		{
			columnsDropDown.Items.Clear();
		}
		hierarchyDropDown.Items.Clear();
		asPicker.SelectedItems.Clear();
		spPicker.SelectedItems.Clear();
		hierarchyDropDown.Enabled = false;
		hierarchyDropDownLabel.Enabled = false;
		spPicker.Enabled = false;
		asPicker.Enabled = false;
		membersToDisplayLabel.Enabled = false;
	}

	private void columnsDropDown_SelectedIndexChanged(object sender, EventArgs e)
	{
		if (!string.IsNullOrEmpty(SelectedColumn) && SelectedColumn != Guid.Empty.ToString("D"))
		{
			SPContentTypeId sPContentTypeId = (SPContentTypeId)SelectedKPIItem["ContentTypeId"];
			if (sPContentTypeId.IsChildOf(ASKpiCTID))
			{
				selectedDimension = null;
				PopulateHierarchiesDropDown(lookForPrevious: false);
			}
			else if (sPContentTypeId.IsChildOf(SharePointKpiCTID))
			{
				configurSpPicker(lookForPrevious: false);
			}
		}
		else
		{
			hierarchyDropDown.Enabled = false;
			hierarchyDropDown.Items.Clear();
			asPicker.Enabled = false;
			asPicker.SelectedItems.Clear();
			spPicker.Enabled = false;
			spPicker.SelectedItems.Clear();
		}
	}

	private void configurSpPicker(bool lookForPrevious)
	{
		spPicker.Configuration.ListUrl = KPIHelper.GetUrlFromProperty(SelectedKPIItem, new Guid("A9EA6E2D-BC5C-4ccc-BAD8-8DDFE519710F"));
		spPicker.Configuration.ViewGuid = new Guid((string)SelectedKPIItem[new Guid("2C7DB8AF-02B0-4177-B77F-15C942C08427")]);
		spPicker.Configuration.ValueFieldGuid = new Guid(SelectedColumn);
		spPicker.Configuration.MultiValue = true;
		spPicker.Enabled = true;
		membersToDisplayLabel.Enabled = true;
		spPicker.SelectedItems.Clear();
		if (membersPlaceHolder.Controls.Contains(asPicker))
		{
			membersPlaceHolder.Controls.Remove(asPicker);
		}
		if (lookForPrevious)
		{
			copyICollection(AssociatedWebPart.MultipleColumnsMembers, spPicker.SelectedItems);
		}
	}

	private void configurAsPicker(bool lookForPrevious)
	{
		asPicker.Configuration.OdcFile = KPIHelper.GetUrlFromProperty(SelectedKPIItem, new Guid("A9EA6E2D-BC5C-4ccc-BAD8-8DDFE519710F"));
		asPicker.Configuration.DimensionName = SelectedColumn;
		asPicker.Configuration.HierarchyName = SelectedHierarchy;
		asPicker.Enabled = true;
		membersToDisplayLabel.Enabled = true;
		if (membersPlaceHolder.Controls.Contains(spPicker))
		{
			membersPlaceHolder.Controls.Remove(spPicker);
		}
		if (lookForPrevious)
		{
			copyICollection(AssociatedWebPart.MultipleColumnsMembers, asPicker.SelectedItems);
		}
		else
		{
			asPicker.SelectedItems.Clear();
		}
	}

	private void hierarchyDropDown_SelectedIndexChanged(object sender, EventArgs e)
	{
		if (!string.IsNullOrEmpty(SelectedHierarchy))
		{
			configurAsPicker(lookForPrevious: false);
			return;
		}
		asPicker.SelectedItems.Clear();
		asPicker.Enabled = false;
	}

	private void displayMultipleIndicatorsCheckBox_CheckedChanged(object sender, EventArgs e)
	{
		if (displayMultipleIndicatorsCheckBox.Checked)
		{
			PopulateMultiColumnControls();
		}
		else
		{
			resetAndDisableDropDowns();
		}
	}

	private static void copyICollection(ICollection<FilterValuePair> Source, ICollection<FilterValuePair> Destination)
	{
		Destination.Clear();
		foreach (FilterValuePair item in Source)
		{
			Destination.Add(item);
		}
	}

	private void SetMultiColumnFilterControls()
	{
		if (CurrentKPIList != null)
		{
			foreach (Kpi kpi in KpiFactory.GetKpis(CurrentKPIList))
			{
				if (kpi.SupportsFiltering)
				{
					displayMultipleIndicatorsCheckBox.Enabled = true;
					break;
				}
			}
		}
		if (displayMultipleIndicatorsCheckBox.Checked && CurrentKPIList != null)
		{
			if (kpisDropDown.Items.Count == 0 || kpisDropDown.SelectedIndex == -1)
			{
				PopulateMultiColumnControls();
			}
		}
		else
		{
			resetAndDisableDropDowns();
		}
	}
}
