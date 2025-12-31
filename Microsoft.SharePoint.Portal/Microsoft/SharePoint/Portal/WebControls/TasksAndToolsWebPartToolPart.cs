using System;
using System.Collections.Specialized;
using System.IO;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[CLSCompliant(false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class TasksAndToolsWebPartToolPart : ToolPart, ICallbackEventHandler, INamingContainer
{
	private const string ToolPartQualifier = "TasksAndToolsToolPart";

	private TasksAndToolsWebPart tandtwp;

	private string toolPartTitle = StringResourceManager.GetString(LocStringId.TATWebpart_ToolPart_Title);

	private string listNameLabelText = StringResourceManager.GetString(LocStringId.TATWebpart_ToolPart_ListNameTextBox_Label);

	private string listNameToolTip = StringResourceManager.GetString(LocStringId.TATWebpart_ToolPart_ListNameTextBox_ToolTip);

	private string fieldDropDownLabelText = StringResourceManager.GetString(LocStringId.TATWebpart_ToolPart_FieldDropDown_Label);

	private string fieldValuesDropDownLabelText = StringResourceManager.GetString(LocStringId.TATWebpart_ToolPart_FieldValuesDropDown_Label);

	private string showPickerBrowseButtonLabelText = StringResourceManager.GetString(LocStringId.TATWebpart_ToolPart_BrowseButton_Label);

	private string browseListSmtButtonAccessibilityLabelText = StringResourceManager.GetString(LocStringId.TATWebpart_ToolPart_BrowseList_AccessibilityLabel);

	private string dropDownWidthLabelText = StringResourceManager.GetString(LocStringId.TATWebpart_ToolPart_WidthTextBox_Label);

	private string dropDownWidthUnitsLabelText = StringResourceManager.GetString(LocStringId.TATWebpart_ToolPart_WidthTextBox_Unit_Label);

	private Table mainTable;

	private TableRow row;

	private TableCell cell;

	private HtmlInputHidden hiddenWebUrlTextBox;

	private HtmlInputHidden hiddenListNameTextBox;

	private Label listNameLabel;

	private Label listNameTextBox;

	private HtmlInputButton browseListSmtButton;

	private Label fieldDropDownLabel;

	private HtmlSelect fieldDropDown;

	private Label fieldValuesDropDownLabel;

	private HtmlSelect fieldValuesDropDown;

	private Label dropDownWidthLabel;

	private TextBox dropDownWidthTextBox;

	private Label dropDownWidthUnitsLabel;

	private string _eventArgument;

	protected override void OnInit(EventArgs e)
	{
		Title = toolPartTitle;
		tandtwp = base.ParentToolPane.SelectedWebPart as TasksAndToolsWebPart;
		if (tandtwp == null)
		{
			throw new WebPartPageUserException(StringResourceManager.GetString(LocStringId.TATWebpart_ParentToolPane_Error));
		}
		base.OnInit(e);
	}

	protected override void OnPreRender(EventArgs e)
	{
		ScriptLink.Register(Page, "PickerTreeDialog.js", SPUtility.ContextCompatibilityLevel < 15, defer: true);
		addListSmtPickerControlClientScript();
		RegisterRePopulateFieldDDClientCallback();
		base.OnPreRender(e);
	}

	protected override void OnLoad(EventArgs e)
	{
		if (Page.IsPostBack && !SPUtility.ValidateFormDigest())
		{
			throw new WebPartPageUserException(StringResourceManager.GetString(LocStringId.TATWebPart_InvalidCanary_Error));
		}
		base.OnLoad(e);
	}

	[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	public override void ApplyChanges()
	{
		tandtwp.TasksAndToolsWebUrl = hiddenWebUrlTextBox.Value;
		tandtwp.TasksAndToolsListName = hiddenListNameTextBox.Value;
		tandtwp.TasksAndToolsWidth = dropDownWidthTextBox.Text + "px;";
		tandtwp.FilterCategory = "";
		tandtwp.FilterFieldValue = "";
		foreach (string key in Page.Request.Form.Keys)
		{
			if (key.Contains("FieldsDropDown") && SPRequestParameterUtility.GetValue<string>(Page.Request, key, SPRequestParameterSource.Form) != null)
			{
				tandtwp.FilterCategory = SPRequestParameterUtility.GetValue<string>(Page.Request, key, SPRequestParameterSource.Form);
			}
			if (key.Contains("FieldValuesDropDown") && SPRequestParameterUtility.GetValue<string>(Page.Request, key, SPRequestParameterSource.Form) != null)
			{
				tandtwp.FilterFieldValue = SPRequestParameterUtility.GetValue<string>(Page.Request, key, SPRequestParameterSource.Form);
			}
		}
		if (string.IsNullOrEmpty(tandtwp.FilterCategory) || string.IsNullOrEmpty(tandtwp.FilterFieldValue))
		{
			throw new WebPartPageUserException(StringResourceManager.GetString(LocStringId.TATWebpart_FilterCriteria_Error));
		}
		base.ApplyChanges();
	}

	private SPList GetList(string webUrl, string listName)
	{
		try
		{
			SPSite site = SPContext.Current.Site;
			SPWeb sPWeb = null;
			sPWeb = site.OpenWeb(webUrl);
			return sPWeb.Lists[listName];
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(926509158u, ULSCat.msoulscat_tasksandtools_cs, ULSTraceLevel.Medium, "Tasks And Tools WebPart ToolPart: Exception trying to get selected list. " + ex.StackTrace);
			return null;
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(926509159u, ULSCat.msoulscat_tasksandtools_cs, ULSTraceLevel.Medium, "Tasks And Tools WebPart ToolPart: Exception trying to get selected list. " + ex2.StackTrace);
			return null;
		}
		catch (FileNotFoundException ex3)
		{
			ULS.SendTraceTag(926509160u, ULSCat.msoulscat_tasksandtools_cs, ULSTraceLevel.Medium, "Tasks And Tools WebPart ToolPart: Exception trying to get selected list. " + ex3.StackTrace);
			return null;
		}
	}

	protected override void CreateChildControls()
	{
		CreateToolPartControls();
		base.CreateChildControls();
	}

	public void RaiseCallbackEvent(string eventArgument)
	{
		_eventArgument = eventArgument;
	}

	public string GetCallbackResult()
	{
		return InvokeCallbackEvent(_eventArgument);
	}

	protected virtual string InvokeCallbackEvent(string eventArg)
	{
		string[] array = eventArg.Split('|');
		string text = "";
		string listName = "";
		string webUrl = "";
		string text2 = "";
		if (array.Length == 3)
		{
			text = array[0];
			listName = array[1];
			text2 = array[2];
		}
		else if (array.Length == 4)
		{
			text = array[0];
			listName = array[1];
			webUrl = array[2];
			text2 = array[3];
		}
		string result = "";
		switch (text2)
		{
		case "fld":
			result = GetFieldData(text, listName);
			break;
		case "fldVals":
			result = GetFieldValuesData(text, listName, webUrl);
			break;
		}
		return result;
	}

	private string GetFieldData(string webUrl, string listName)
	{
		string text = "";
		SPList list = GetList(webUrl, listName);
		if (list != null)
		{
			foreach (SPField field in list.Fields)
			{
				if (!field.Hidden && field.Filterable)
				{
					switch (field.Type)
					{
					case SPFieldType.Choice:
					{
						SPFieldChoice sPFieldChoice = (SPFieldChoice)field;
						text += sPFieldChoice.Title;
						text += "^";
						text += sPFieldChoice.InternalName;
						text += "|";
						break;
					}
					case SPFieldType.MultiChoice:
					{
						SPFieldMultiChoice sPFieldMultiChoice = (SPFieldMultiChoice)field;
						text += sPFieldMultiChoice.Title;
						text += "^";
						text += sPFieldMultiChoice.InternalName;
						text += "|";
						break;
					}
					}
				}
			}
		}
		return text;
	}

	private string GetFieldValuesData(string fieldName, string listName, string webUrl)
	{
		string text = "";
		SPList list = GetList(webUrl, listName);
		if (list != null)
		{
			SPField fieldByInternalName = list.Fields.GetFieldByInternalName(fieldName);
			StringCollection stringCollection = new StringCollection();
			switch (fieldByInternalName.Type)
			{
			case SPFieldType.Choice:
			{
				SPFieldChoice sPFieldChoice = (SPFieldChoice)fieldByInternalName;
				stringCollection = sPFieldChoice.Choices;
				break;
			}
			case SPFieldType.MultiChoice:
			{
				SPFieldMultiChoice sPFieldMultiChoice = (SPFieldMultiChoice)fieldByInternalName;
				stringCollection = sPFieldMultiChoice.Choices;
				break;
			}
			}
			StringEnumerator enumerator = stringCollection.GetEnumerator();
			try
			{
				while (enumerator.MoveNext())
				{
					string current = enumerator.Current;
					text += current;
					text += "^";
					text += current;
					text += "|";
				}
			}
			finally
			{
				if (enumerator is IDisposable disposable)
				{
					disposable.Dispose();
				}
			}
		}
		return text;
	}

	private void CreateToolPartControls()
	{
		mainTable = new Table();
		mainTable.CellPadding = 2;
		mainTable.CellSpacing = 2;
		mainTable.Style["border-collapse"] = "collapse";
		listNameLabel = new Label();
		listNameLabel.Text = SPHttpUtility.HtmlEncode(listNameLabelText);
		row = new TableRow();
		cell = new TableCell();
		cell.Controls.Add(listNameLabel);
		row.Cells.Add(cell);
		mainTable.Rows.Add(row);
		listNameTextBox = new Label();
		listNameTextBox.Width = Unit.Pixel(300);
		listNameTextBox.ID = "TasksAndToolsToolPartListNameTextBox";
		listNameTextBox.ToolTip = listNameToolTip;
		if (!string.IsNullOrEmpty(tandtwp.TasksAndToolsListName) && !string.IsNullOrEmpty(tandtwp.TasksAndToolsWebUrl))
		{
			listNameTextBox.Text = SPHttpUtility.HtmlEncode(tandtwp.TasksAndToolsWebUrl + "/" + tandtwp.TasksAndToolsListName);
		}
		browseListSmtButton = new HtmlInputButton();
		browseListSmtButton.Attributes.Add("Title", browseListSmtButtonAccessibilityLabelText);
		browseListSmtButton.ID = "TasksAndToolsToolPartbrowseListSmtButton";
		browseListSmtButton.Attributes.Add("onClick", "mso_launchListSmtPicker()");
		browseListSmtButton.Value = showPickerBrowseButtonLabelText;
		TableCell tableCell = new TableCell();
		tableCell.Controls.Add(new LiteralControl("<div>"));
		tableCell.Controls.Add(listNameTextBox);
		tableCell.Controls.Add(browseListSmtButton);
		tableCell.Controls.Add(new LiteralControl("</div>"));
		row = new TableRow();
		row.Cells.Add(tableCell);
		mainTable.Rows.Add(row);
		fieldDropDownLabel = new Label();
		fieldDropDownLabel.Text = SPHttpUtility.HtmlEncode(fieldDropDownLabelText);
		row = new TableRow();
		cell = new TableCell();
		cell.Controls.Add(fieldDropDownLabel);
		row.Cells.Add(cell);
		mainTable.Rows.Add(row);
		fieldDropDown = new HtmlSelect();
		fieldDropDown.ID = "TasksAndToolsToolPartFieldsDropDown";
		fieldDropDown.EnableViewState = false;
		row = new TableRow();
		cell = new TableCell();
		cell.Controls.Add(fieldDropDown);
		row.Cells.Add(cell);
		mainTable.Rows.Add(row);
		fieldValuesDropDownLabel = new Label();
		fieldValuesDropDownLabel.Text = SPHttpUtility.HtmlEncode(fieldValuesDropDownLabelText);
		row = new TableRow();
		cell = new TableCell();
		cell.Controls.Add(fieldValuesDropDownLabel);
		row.Cells.Add(cell);
		mainTable.Rows.Add(row);
		fieldValuesDropDown = new HtmlSelect();
		fieldValuesDropDown.ID = "TasksAndToolsToolPartFieldValuesDropDown";
		fieldValuesDropDown.EnableViewState = false;
		row = new TableRow();
		cell = new TableCell();
		cell.Controls.Add(fieldValuesDropDown);
		row.Cells.Add(cell);
		mainTable.Rows.Add(row);
		dropDownWidthLabel = new Label();
		dropDownWidthLabel.Text = SPHttpUtility.HtmlEncode(dropDownWidthLabelText);
		row = new TableRow();
		cell = new TableCell();
		cell.Controls.Add(dropDownWidthLabel);
		row.Cells.Add(cell);
		mainTable.Rows.Add(row);
		dropDownWidthTextBox = new TextBox();
		dropDownWidthTextBox.Width = Unit.Pixel(100);
		dropDownWidthTextBox.ID = "TasksAndToolsToolPartDropDownWidth";
		if (!string.IsNullOrEmpty(tandtwp.TasksAndToolsWidth))
		{
			string text = tandtwp.TasksAndToolsWidth.Substring(0, checked(tandtwp.TasksAndToolsWidth.Length - 3));
			dropDownWidthTextBox.Text = text;
		}
		row = new TableRow();
		cell = new TableCell();
		cell.Controls.Add(dropDownWidthTextBox);
		dropDownWidthUnitsLabel = new Label();
		dropDownWidthUnitsLabel.Text = SPHttpUtility.HtmlEncode(dropDownWidthUnitsLabelText);
		cell.Controls.Add(dropDownWidthUnitsLabel);
		row.Cells.Add(cell);
		mainTable.Rows.Add(row);
		Controls.Add(mainTable);
		hiddenWebUrlTextBox = new HtmlInputHidden();
		hiddenWebUrlTextBox.ID = "TasksAndToolsToolPartHiddenWebUrlTextBox";
		if (!string.IsNullOrEmpty(tandtwp.TasksAndToolsWebUrl))
		{
			hiddenWebUrlTextBox.Value = tandtwp.TasksAndToolsWebUrl;
		}
		hiddenListNameTextBox = new HtmlInputHidden();
		hiddenListNameTextBox.ID = "TasksAndToolsToolPartHiddenListNameTextBox";
		if (!string.IsNullOrEmpty(tandtwp.TasksAndToolsListName))
		{
			hiddenListNameTextBox.Value = tandtwp.TasksAndToolsListName;
		}
		Controls.Add(hiddenWebUrlTextBox);
		Controls.Add(hiddenListNameTextBox);
		if (!string.IsNullOrEmpty(tandtwp.FilterCategory))
		{
			PopulateFilterFieldDropDown();
		}
		if (!string.IsNullOrEmpty(tandtwp.FilterFieldValue))
		{
			PopulateFilterValueDropDown();
		}
		RegisterFieldsDDClientCallBackCode();
	}

	private void PopulateFilterFieldDropDown()
	{
		try
		{
			fieldDropDown.Items.Clear();
			ListItem listItem = null;
			string value = hiddenWebUrlTextBox.Value;
			string value2 = hiddenListNameTextBox.Value;
			if (string.IsNullOrEmpty(value) || string.IsNullOrEmpty(value2))
			{
				return;
			}
			SPList list = GetList(value, value2);
			if (list == null)
			{
				return;
			}
			foreach (SPField field in list.Fields)
			{
				if (field.Hidden || !field.Filterable)
				{
					continue;
				}
				switch (field.Type)
				{
				case SPFieldType.Choice:
				{
					SPFieldChoice sPFieldChoice = (SPFieldChoice)field;
					listItem = new ListItem(sPFieldChoice.Title, sPFieldChoice.InternalName);
					if (!string.IsNullOrEmpty(tandtwp.FilterCategory))
					{
						listItem.Selected = sPFieldChoice.Title == tandtwp.FilterCategory;
					}
					fieldDropDown.Items.Add(listItem);
					break;
				}
				case SPFieldType.MultiChoice:
				{
					SPFieldMultiChoice sPFieldMultiChoice = (SPFieldMultiChoice)field;
					listItem = new ListItem(sPFieldMultiChoice.Title, sPFieldMultiChoice.InternalName);
					if (!string.IsNullOrEmpty(tandtwp.FilterCategory))
					{
						listItem.Selected = sPFieldMultiChoice.InternalName == tandtwp.FilterCategory;
					}
					fieldDropDown.Items.Add(listItem);
					break;
				}
				}
			}
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(926509161u, ULSCat.msoulscat_tasksandtools_cs, ULSTraceLevel.Medium, "TasksAndToolsWebPartToolPart: Exception caught populating Filter Field dropdown." + ex.StackTrace);
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(926509162u, ULSCat.msoulscat_tasksandtools_cs, ULSTraceLevel.Medium, "TasksAndToolsWebPartToolPart: Exception caught populating Filter Field dropdown." + ex2.StackTrace);
		}
		catch (InvalidCastException ex3)
		{
			ULS.SendTraceTag(926509163u, ULSCat.msoulscat_tasksandtools_cs, ULSTraceLevel.Medium, "TasksAndToolsWebPartToolPart: Exception caught populating Filter Field dropdown." + ex3.StackTrace);
		}
	}

	private void PopulateFilterValueDropDown()
	{
		try
		{
			fieldValuesDropDown.Items.Clear();
			ListItem listItem = null;
			string value = hiddenWebUrlTextBox.Value;
			string value2 = hiddenListNameTextBox.Value;
			if (string.IsNullOrEmpty(value) || string.IsNullOrEmpty(value2))
			{
				return;
			}
			SPList list = GetList(value, value2);
			if (list == null || fieldDropDown.Items.Count <= 0 || string.IsNullOrEmpty(fieldDropDown.Value))
			{
				return;
			}
			SPField fieldByInternalName = list.Fields.GetFieldByInternalName(fieldDropDown.Value);
			StringCollection stringCollection = new StringCollection();
			switch (fieldByInternalName.Type)
			{
			case SPFieldType.Choice:
			{
				SPFieldChoice sPFieldChoice = (SPFieldChoice)fieldByInternalName;
				stringCollection = sPFieldChoice.Choices;
				break;
			}
			case SPFieldType.MultiChoice:
			{
				SPFieldMultiChoice sPFieldMultiChoice = (SPFieldMultiChoice)fieldByInternalName;
				stringCollection = sPFieldMultiChoice.Choices;
				break;
			}
			}
			StringEnumerator enumerator = stringCollection.GetEnumerator();
			try
			{
				while (enumerator.MoveNext())
				{
					string current = enumerator.Current;
					listItem = new ListItem(current, current);
					if (!string.IsNullOrEmpty(tandtwp.FilterFieldValue))
					{
						listItem.Selected = current == tandtwp.FilterFieldValue;
					}
					fieldValuesDropDown.Items.Add(listItem);
				}
			}
			finally
			{
				if (enumerator is IDisposable disposable)
				{
					disposable.Dispose();
				}
			}
		}
		catch (InvalidCastException ex)
		{
			ULS.SendTraceTag(947206266u, ULSCat.msoulscat_tasksandtools_cs, ULSTraceLevel.Medium, "TasksAndToolsWebPartToolPart: Exception caught populating Filter Value dropdown." + ex.StackTrace);
		}
		catch (ArgumentException ex2)
		{
			ULS.SendTraceTag(947206448u, ULSCat.msoulscat_tasksandtools_cs, ULSTraceLevel.Medium, "TasksAndToolsWebPartToolPart: Exception caught populating Filter Value dropdown." + ex2.StackTrace);
		}
		catch (SPException ex3)
		{
			ULS.SendTraceTag(947206449u, ULSCat.msoulscat_tasksandtools_cs, ULSTraceLevel.Medium, "TasksAndToolsWebPartToolPart: Exception caught populating Filter Value dropdown." + ex3.StackTrace);
		}
	}

	private void RegisterFieldsDDClientCallBackCode()
	{
		fieldDropDown.Attributes.Add("onchange", "GetFieldValues(this.options[this.selectedIndex].value  + '|' + document.getElementById('" + hiddenListNameTextBox.ClientID + "').value + '|' + document.getElementById('" + hiddenWebUrlTextBox.ClientID + "').value + '|fldVals' , 'context');");
		string callbackEventReference = Page.ClientScript.GetCallbackEventReference(this, "evntarg", "FieldDDClientCallback", "context", "FieldDDClientCallbackError", useAsync: true);
		string script = "function GetFieldValues(evntarg, context){ " + callbackEventReference + "; }";
		SPPageContentManager.RegisterClientScriptBlock(Page, typeof(TasksAndToolsWebPartToolPart), "GetFieldValues", script);
		string script2 = " function FieldDDClientCallback(result,context)\r\n                                {\r\n                                    var fieldValDropDown = document.getElementById(\"" + fieldValuesDropDown.ClientID + "\");\r\n                                    if(!fieldValDropDown)\r\n                                        return;\r\n                                    fieldValDropDown.length = 0;\r\n                                    if(!result)\r\n                                        return;\r\n                                    var rows = result.split('|'); \r\n                                    for (var i = 0; i < (rows.length -1 ); ++i)\r\n                                    {\r\n                                        var values = rows[i].split('^');\r\n                                        var option = document.createElement(\"OPTION\");\r\n                                        option.text = values[0];     \r\n                                        option.value = values[1];\r\n                                        fieldValDropDown.options.add(option);\r\n\t\t\t                        }\r\n                                }";
		SPPageContentManager.RegisterClientScriptBlock(Page, typeof(TasksAndToolsWebPartToolPart), "FieldDDClientCallback", script2);
		string script3 = "\r\n            function FieldDDClientCallbackError(result, clientsideString)\r\n            { \r\n                alert(result);               \r\n            }";
		SPPageContentManager.RegisterClientScriptBlock(Page, typeof(TasksAndToolsWebPartToolPart), "FieldDDClientCallbackError", script3);
	}

	private void addListSmtPickerControlClientScript()
	{
		string script = "\r\n                function mso_launchListSmtPicker()\r\n                {\r\n                    if (!document.getElementById) return;\r\n\r\n                    var listTextBox = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(listNameTextBox.ClientID) + "');\r\n                    if (listTextBox == null) return;\r\n\r\n                    var serverUrl = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(SPContext.Current.Site.ServerRelativeUrl) + "';\r\n                    var hiddenWebUrlTextbox = null;\r\n                    var hiddenListNameTextbox = null;\r\n\r\n                    var callback = function(results)\r\n                    {\r\n                        if (results == null \r\n                        || results[1] == null\r\n                        || results[2] == null) return;\r\n\r\n                        var listUrl = '';\r\n                        if (listUrl.substring(listUrl.length-1) != '/') listUrl = listUrl + '/';\r\n                        if (results[1].charAt(0) == '/') results[1] = results[1].substring(1);\r\n                        listUrl = listUrl + results[1];\r\n\r\n                        hiddenWebUrlTextbox = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(hiddenWebUrlTextBox.ClientID) + "');\r\n                        hiddenWebUrlTextbox.value = listUrl;\r\n                        hiddenListNameTextbox = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(hiddenListNameTextBox.ClientID) + "');\r\n                        hiddenListNameTextbox.value = results[2];\r\n\r\n                        if (listUrl.substring(listUrl.length-1) != '/') listUrl = listUrl + '/';\r\n                        if (results[2].charAt(0) == '/') results[2] = results[2].substring(1);\r\n                        listUrl = listUrl + results[2];\r\n                        listTextBox.innerText = listUrl;\r\n                    };\r\n                    LaunchPickerTreeDialog('TasksAndToolsPickerSelectListTitle','TasksAndToolsPickerSelectListText','websLists','', serverUrl,'','','','/_layouts/images/smt_icon.gif','', callback, '', '');\r\n                    \r\n                    var fieldValsDropDown = document.getElementById(\"" + fieldValuesDropDown.ClientID + "\");\r\n                    fieldValsDropDown.length = 0;\r\n                    if(hiddenWebUrlTextbox != null && hiddenListNameTextbox != null)\r\n                    {\r\n                        RePopulateFieldValues(hiddenWebUrlTextbox.value + '|' +  hiddenListNameTextbox.value + '|fld', 'context');\r\n                    }\r\n                }";
		SPPageContentManager.RegisterClientScriptBlock(Page, typeof(TasksAndToolsWebPartToolPart), "mso_launchListSmtPicker", script);
	}

	private void RegisterRePopulateFieldDDClientCallback()
	{
		string callbackEventReference = Page.ClientScript.GetCallbackEventReference(this, "evntArg", "RePopulateFieldDDClientCallback", "context", "RePopulateFieldDDClientCallbackError", useAsync: true);
		string script = "function RePopulateFieldValues(evntArg, context) { " + callbackEventReference + "; }";
		SPPageContentManager.RegisterClientScriptBlock(Page, typeof(TasksAndToolsWebPartToolPart), "RePopulateFieldValues", script);
		string script2 = "\r\n                function RePopulateFieldDDClientCallback(result,context)\r\n                {\r\n                    var fieldDropDown = document.getElementById(\"" + fieldDropDown.ClientID + "\");\r\n                    if(!fieldDropDown)\r\n                        return;\r\n                    fieldDropDown.length = 0;\r\n                    if(!result)\r\n                        return;\r\n                    var rows = result.split('|'); \r\n                    if(rows.length == 2)\r\n                    {\r\n                        var option = document.createElement(\"OPTION\");\r\n                        option.innerText = '';\r\n                        option.value= '';\r\n                        fieldDropDown.appendChild(option);\r\n                    }\r\n                    for (var i = 0; i < (rows.length -1 ); ++i)\r\n                    {\r\n                        var values = rows[i].split('^');\r\n                        var option = document.createElement(\"OPTION\");\r\n                        option.text = values[0];     \r\n                        option.value = values[1];\r\n                        fieldDropDown.options.add(option);\r\n                    }\r\n                    if (fieldDropDown.fireEvent)\r\n                        fieldDropDown.fireEvent('onchange');\r\n                    else if (fieldDropDown.onchange)\r\n                        fieldDropDown.onchange();\r\n                }";
		SPPageContentManager.RegisterClientScriptBlock(Page, typeof(TasksAndToolsWebPartToolPart), "RegisterRePopulateFieldDDClientCallback", script2);
		string script3 = "\r\n            function RePopulateFieldDDClientCallbackError(result, clientsideString)\r\n            { \r\n                alert(result);               \r\n            }";
		SPPageContentManager.RegisterClientScriptBlock(Page, typeof(TasksAndToolsWebPartToolPart), "RePopulateFieldDDClientCallbackError", script3);
	}
}
