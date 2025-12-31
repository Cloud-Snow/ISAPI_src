using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class EditView : LayoutsPageBase
{
	private const string Referrer = "Referrer";

	private const string WebPartId = "WebPartId";

	private const string DescendingSuffix = " DESC";

	private const string Position = "Position";

	private const string IsDisplayed = "IsDisplayed";

	private const string IsTitle = "IsTitle";

	private const string Name = "Name";

	private const string NoOfFiltersField = "NoOfFiltersField";

	private const string NoOfQueriesField = "NoOfQueriesField";

	private const int TotalNoOfFilters = 5;

	private const int TotalNoOfQueries = 5;

	private BusinessDataListWebPart webPart;

	private IEntity entity;

	private IView bdcView;

	private View view;

	private UserProfile userProfile;

	private SPLimitedWebPartManager wpManager;

	private string strReferrer;

	private IList<IFilter> currentFilterCollection;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton queryFromUser;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton queryAllItems;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton queryCriteria;

	protected CheckBox allowUserQueries;

	protected DropDownList[] queryFilters;

	protected DropDownList[] queryOperators;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton[] queryValue;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox[] queryValueTxt;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton[] queryProfileProperty;

	protected DropDownList[] queryProfileProperties;

	protected DropDownList queryFilters0;

	protected DropDownList queryFilters1;

	protected DropDownList queryFilters2;

	protected DropDownList queryFilters3;

	protected DropDownList queryFilters4;

	protected DropDownList queryOperators0;

	protected DropDownList queryOperators1;

	protected DropDownList queryOperators2;

	protected DropDownList queryOperators3;

	protected DropDownList queryOperators4;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton queryValue0;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton queryValue1;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton queryValue2;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton queryValue3;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton queryValue4;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox queryValueTxt0;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox queryValueTxt1;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox queryValueTxt2;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox queryValueTxt3;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox queryValueTxt4;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton queryProfileProperty0;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton queryProfileProperty1;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton queryProfileProperty2;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton queryProfileProperty3;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton queryProfileProperty4;

	protected DropDownList queryProfileProperties0;

	protected DropDownList queryProfileProperties1;

	protected DropDownList queryProfileProperties2;

	protected DropDownList queryProfileProperties3;

	protected DropDownList queryProfileProperties4;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox textItemLimit;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton noLimit;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton allowLimit;

	protected Table columnTable;

	protected RadioButton filterFromUser;

	protected RadioButton filterCriteria;

	protected DropDownList filterFilters0;

	protected DropDownList filterFilters1;

	protected DropDownList filterFilters2;

	protected DropDownList filterFilters3;

	protected DropDownList filterFilters4;

	protected DropDownList filterOperators0;

	protected DropDownList filterOperators1;

	protected DropDownList filterOperators2;

	protected DropDownList filterOperators3;

	protected DropDownList filterOperators4;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox filterValueTxt0;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox filterValueTxt1;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox filterValueTxt2;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox filterValueTxt3;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox filterValueTxt4;

	protected DropDownList[] filterFilters;

	protected DropDownList[] filterOperators;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox[] filterValueTxt;

	protected DropDownList firstColumn;

	protected RadioButton sortAsc1;

	protected RadioButton sortDsc1;

	protected DropDownList secondColumn;

	protected RadioButton sortAsc2;

	protected RadioButton sortDsc2;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox textPageLimit;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton noPaging;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton allowPaging;

	protected Button BtnCancel;

	protected PlaceHolder filterContainer;

	protected Microsoft.SharePoint.WebControls.InputFormCustomValidator CustValItemLimit;

	protected Label ItemLimitDescription;

	protected Label QuerySectionDescription;

	protected Label FilterSectionDescription;

	private IList<IFilter> CurrentFilterCollection
	{
		get
		{
			if (currentFilterCollection == null)
			{
				currentFilterCollection = new List<IFilter>();
				IMethodInstance methodInstanceToExecute = webPart.GetMethodInstanceToExecute();
				if (methodInstanceToExecute != null)
				{
					foreach (IFilter filter in methodInstanceToExecute.GetFilters())
					{
						if (BdcUtility.CheckPropertyValue(filter.FilterDescriptor, "IsDefault", typeof(bool), true))
						{
							currentFilterCollection.Insert(0, filter);
						}
						else
						{
							currentFilterCollection.Add(filter);
						}
					}
				}
			}
			return currentFilterCollection;
		}
	}

	protected override void OnInitComplete(EventArgs e)
	{
		base.OnInitComplete(e);
		InitializeArrays();
		PopulateOperatorSection(queryOperators);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		BtnCancel.CausesValidation = false;
		if (Page.IsPostBack)
		{
			strReferrer = ViewState["Referrer"].ToString();
			SPPageContentManager.RegisterHiddenField(Page, "NoOfFiltersField", SPRequestParameterUtility.GetValueCheckType<int>(Page.Request, "NoOfFiltersField", SPRequestParameterSource.Form));
			SPPageContentManager.RegisterHiddenField(Page, "NoOfQueriesField", SPRequestParameterUtility.GetValueCheckType<int>(Page.Request, "NoOfQueriesField", SPRequestParameterSource.Form));
		}
		else
		{
			strReferrer = SPRequestParameterUtility.GetValue<string>(base.Request, "PageUrl");
			if (strReferrer == null || strReferrer.Length <= 0)
			{
				ULS.SendTraceTag(962884455u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "PageInfo.GetPageInfo().UrlReferer is null or empty");
				return;
			}
			ViewState["Referrer"] = strReferrer;
		}
		try
		{
			Guid? value = SPRequestParameterUtility.GetValue<Guid?>(Page.Request, "WebPartId");
			if (!value.HasValue)
			{
				ULS.SendTraceTag(962884456u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Page.Request.QueryString[WebPartId] is null or empty");
				return;
			}
			SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
			wpManager = contextWeb.GetLimitedWebPartManager(strReferrer, PersonalizationScope.Shared);
			webPart = (BusinessDataListWebPart)wpManager.WebParts[value.Value];
			if (webPart == null)
			{
				ULS.SendTraceTag(1667326775u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "EditView page: Could not find the webpart on the referrer page.");
				return;
			}
			if (webPart.View == null)
			{
				webPart.View = webPart.GetDefaultView();
			}
			view = webPart.View;
			entity = webPart.BdcEntity;
			bdcView = webPart.GetBdcView();
			ProfileLoader profileLoader = ProfileLoader.GetProfileLoader();
			userProfile = profileLoader.GetUserProfile();
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(962884457u, ULSCat.msoulscat_SPS_BusinessData, ex, "Unexpected exception in edit view page. 'strReferrer' was {0}", (strReferrer == null) ? "[NULL]" : strReferrer);
		}
		if (view == null)
		{
			return;
		}
		IFieldCollection fields = webPart.GetBdcView().Fields;
		FillColumnsSection(fields);
		if (Page.IsPostBack)
		{
			return;
		}
		SPPageContentManager.RegisterHiddenField(Page, "NoOfFiltersField", view.FilterValues.Count.ToString(CultureInfo.CurrentCulture));
		SPPageContentManager.RegisterHiddenField(Page, "NoOfQueriesField", view.QueryValues.Count.ToString(CultureInfo.CurrentCulture));
		FillQuerySection();
		FillItemLimitSection();
		firstColumn.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.View_None)));
		secondColumn.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.View_None)));
		FillFilterSection(fields);
		string[] array = view.SortExpression.Split(',');
		checked
		{
			for (int i = 0; i < array.Length; i++)
			{
				string text = array[i].Trim();
				if (!string.IsNullOrEmpty(text))
				{
					bool flag = true;
					if (text.Length > " DESC".Length && text.Substring(text.Length - " DESC".Length).ToUpper(CultureInfo.InvariantCulture) == " DESC")
					{
						text = text.Substring(0, text.Length - " DESC".Length);
						flag = false;
					}
					DropDownList dropDownList;
					RadioButton radioButton;
					RadioButton radioButton2;
					if (i == 0)
					{
						dropDownList = firstColumn;
						radioButton = sortAsc1;
						radioButton2 = sortDsc1;
					}
					else
					{
						dropDownList = secondColumn;
						radioButton = sortAsc2;
						radioButton2 = sortDsc2;
					}
					dropDownList.SelectedValue = text;
					radioButton.Checked = flag;
					radioButton2.Checked = !flag;
				}
			}
			FillPagingSection();
		}
	}

	protected void BtnSave_Click(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			return;
		}
		View view = webPart.View;
		View view2 = new View();
		view2.DisplayStreamableFields = view.DisplayStreamableFields;
		view2.QueryValues.Clear();
		view2.RetrieveAllItems = queryAllItems.Checked;
		view2.AllowUserQueries = allowUserQueries.Checked || queryFromUser.Checked;
		checked
		{
			if (queryCriteria.Checked)
			{
				int value = SPRequestParameterUtility.GetValue<int>(Page.Request, "NoOfQueriesField", SPRequestParameterSource.Form);
				for (int i = 0; i < value; i++)
				{
					Filter filter = Filter.FromEncoded(queryFilters[i].SelectedValue, queryOperators[i].SelectedValue, queryValueTxt[i].Text);
					filter.IsValueProfileProperty = queryProfileProperty[i].Checked;
					if (filter.IsValueProfileProperty)
					{
						filter.Value = BusinessDataListWebPart.UserProfileQueryPrefix + " " + queryProfileProperties[i].SelectedValue;
					}
					else
					{
						filter.Value = queryValueTxt[i].Text;
					}
					view2.QueryValues.Add(filter);
				}
			}
			if (allowLimit.Checked)
			{
				view2.AllowItemLimiting = true;
				view2.MaxItems = uint.Parse(textItemLimit.Text, CultureInfo.CurrentCulture);
			}
			else
			{
				view2.AllowItemLimiting = false;
				view2.MaxItems = 0u;
			}
			string[] array = (string[])ViewState["fieldNames"];
			Hashtable hashtable = new Hashtable();
			for (int j = 0; j < array.Length; j++)
			{
				CheckBox checkBox = (CheckBox)columnTable.FindControl("IsDisplayed" + j);
				if (checkBox.Checked)
				{
					DropDownList dropDownList = (DropDownList)columnTable.FindControl("Position" + j);
					hashtable[dropDownList.SelectedIndex] = array[j];
				}
				RadioButton radioButton = (RadioButton)columnTable.FindControl("IsTitle" + j);
				if (radioButton.Checked)
				{
					view2.TitleField = array[j];
				}
			}
			view2.Fields.Clear();
			for (int k = 0; k < array.Length; k++)
			{
				if (hashtable[k] != null)
				{
					view2.Fields.Add((string)hashtable[k]);
				}
			}
			view2.FilterValues.Clear();
			if (filterCriteria.Checked)
			{
				int value2 = SPRequestParameterUtility.GetValue<int>(Page.Request, "NoOfFiltersField", SPRequestParameterSource.Form);
				for (int l = 0; l < value2; l++)
				{
					Filter item = Filter.FromEncoded(filterFilters[l].SelectedValue, filterOperators[l].SelectedValue, filterValueTxt[l].Text);
					view2.FilterValues.Add(item);
				}
			}
			view2.SortExpression = "";
			if (firstColumn.SelectedIndex > 0)
			{
				view2.SortExpression = firstColumn.SelectedValue;
				if (sortDsc1.Checked)
				{
					view2.SortExpression += " DESC";
				}
			}
			if (secondColumn.SelectedIndex > 0)
			{
				if (!string.IsNullOrEmpty(view2.SortExpression))
				{
					view2.SortExpression += ",";
				}
				view2.SortExpression += secondColumn.SelectedValue;
				if (sortDsc2.Checked)
				{
					view2.SortExpression += " DESC";
				}
			}
			if (allowPaging.Checked)
			{
				view2.AllowPaging = true;
				view2.MaxItemsInPage = uint.Parse(textPageLimit.Text, CultureInfo.CurrentCulture);
			}
			else
			{
				view2.AllowPaging = false;
				view2.MaxItemsInPage = 0u;
			}
			webPart.View = view2;
			string listXsl = BusinessDataWebPartXsl.GetListXsl(webPart.Xsl, view, view2, bdcView);
			webPart.Xsl = listXsl;
			webPart.ClearXslCache();
			wpManager.SaveChanges(webPart);
			Redirect();
		}
	}

	protected void BtnCancel_Click(object sender, EventArgs e)
	{
		Redirect();
	}

	protected void CustomValidatorColumn(object source, ServerValidateEventArgs args)
	{
		string[] array = (string[])ViewState["fieldNames"];
		args.IsValid = false;
		for (int i = 0; i < array.Length; i = checked(i + 1))
		{
			CheckBox checkBox = (CheckBox)columnTable.FindControl("IsDisplayed" + i);
			if (checkBox.Checked)
			{
				args.IsValid = true;
				break;
			}
		}
	}

	protected void CustomValidatorItemLimit(object source, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		if (!allowLimit.Checked)
		{
			return;
		}
		args.IsValid = false;
		if (!string.IsNullOrEmpty(textItemLimit.Text))
		{
			int num = 0;
			try
			{
				num = int.Parse(textItemLimit.Text, CultureInfo.CurrentCulture);
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(962884458u, ULSCat.msoulscat_SPS_BusinessData, ex);
				return;
			}
			if (num > 0)
			{
				args.IsValid = true;
			}
		}
	}

	protected void CustomValidatorPageLimit(object source, ServerValidateEventArgs args)
	{
		if (!allowPaging.Checked)
		{
			return;
		}
		args.IsValid = false;
		if (!string.IsNullOrEmpty(textPageLimit.Text))
		{
			int num = 0;
			try
			{
				num = int.Parse(textPageLimit.Text, CultureInfo.CurrentCulture);
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(962884459u, ULSCat.msoulscat_SPS_BusinessData, ex);
				return;
			}
			if (num > 0)
			{
				args.IsValid = true;
			}
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		AddScripts();
		UpdateQueryOperatorSection();
		FillTableHeaderPointers();
		checked
		{
			for (int i = 0; i < 5; i++)
			{
				queryValueTxt[i].Attributes["onchange"] = "if(this.value != '') document.getElementById('" + queryCriteria.ClientID + "').checked = true;";
			}
			for (int j = 0; j < 5; j++)
			{
				filterValueTxt[j].Attributes["onchange"] = "if(this.value != '') document.getElementById('" + filterCriteria.ClientID + "').checked = true;";
			}
		}
	}

	protected override void Render(HtmlTextWriter writer)
	{
		for (int i = 0; i < 5; i = checked(i + 1))
		{
			base.ClientScript.RegisterForEventValidation(queryOperators[i].UniqueID, "0");
			base.ClientScript.RegisterForEventValidation(queryOperators[i].UniqueID, "1");
			base.ClientScript.RegisterForEventValidation(queryOperators[i].UniqueID, "2");
			base.ClientScript.RegisterForEventValidation(queryOperators[i].UniqueID, "3");
			base.ClientScript.RegisterForEventValidation(queryOperators[i].UniqueID, "4");
			base.ClientScript.RegisterForEventValidation(queryOperators[i].UniqueID, "5");
			base.ClientScript.RegisterForEventValidation(queryOperators[i].UniqueID, "6");
			base.ClientScript.RegisterForEventValidation(queryOperators[i].UniqueID, "7");
			base.ClientScript.RegisterForEventValidation(queryOperators[i].UniqueID, "8");
		}
		base.Render(writer);
	}

	private void InitializeArrays()
	{
		queryFilters = new DropDownList[5] { queryFilters0, queryFilters1, queryFilters2, queryFilters3, queryFilters4 };
		queryOperators = new DropDownList[5] { queryOperators0, queryOperators1, queryOperators2, queryOperators3, queryOperators4 };
		queryValueTxt = new Microsoft.SharePoint.WebControls.InputFormTextBox[5] { queryValueTxt0, queryValueTxt1, queryValueTxt2, queryValueTxt3, queryValueTxt4 };
		queryValue = new Microsoft.SharePoint.WebControls.InputFormRadioButton[5] { queryValue0, queryValue1, queryValue2, queryValue3, queryValue4 };
		queryProfileProperty = new Microsoft.SharePoint.WebControls.InputFormRadioButton[5] { queryProfileProperty0, queryProfileProperty1, queryProfileProperty2, queryProfileProperty3, queryProfileProperty4 };
		queryProfileProperties = new DropDownList[5] { queryProfileProperties0, queryProfileProperties1, queryProfileProperties2, queryProfileProperties3, queryProfileProperties4 };
		filterFilters = new DropDownList[5] { filterFilters0, filterFilters1, filterFilters2, filterFilters3, filterFilters4 };
		filterOperators = new DropDownList[5] { filterOperators0, filterOperators1, filterOperators2, filterOperators3, filterOperators4 };
		filterValueTxt = new Microsoft.SharePoint.WebControls.InputFormTextBox[5] { filterValueTxt0, filterValueTxt1, filterValueTxt2, filterValueTxt3, filterValueTxt4 };
	}

	private void Redirect()
	{
		if (strReferrer != null)
		{
			SPUtility.Redirect(strReferrer, SPRedirectFlags.Default, HttpContext.Current);
		}
	}

	private void CreateTableHeader()
	{
		TableRow tableRow = new TableRow();
		TableCell tableCell = new TableCell();
		tableCell.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.View_Display));
		tableCell.ID = "IsDisplayed";
		tableCell.Style[HtmlTextWriterStyle.FontWeight] = "bold";
		tableCell.Style[HtmlTextWriterStyle.TextAlign] = "center";
		tableRow.Cells.Add(tableCell);
		TableCell tableCell2 = new TableCell();
		tableCell2.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.View_Title));
		tableCell2.ID = "IsTitle";
		tableCell2.Style[HtmlTextWriterStyle.FontWeight] = "bold";
		tableCell2.Style[HtmlTextWriterStyle.TextAlign] = "center";
		tableRow.Cells.Add(tableCell2);
		TableCell tableCell3 = new TableCell();
		tableCell3.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.View_Column_Name));
		tableCell3.ID = "Name";
		tableCell3.Style[HtmlTextWriterStyle.FontWeight] = "bold";
		tableCell3.Style[HtmlTextWriterStyle.TextAlign] = "left";
		tableRow.Cells.Add(tableCell3);
		TableCell tableCell4 = new TableCell();
		tableCell4.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.View_Position));
		tableCell4.ID = "Position";
		tableCell4.Style[HtmlTextWriterStyle.FontWeight] = "bold";
		tableCell4.Style[HtmlTextWriterStyle.TextAlign] = "center";
		tableRow.Cells.Add(tableCell4);
		columnTable.Rows.Add(tableRow);
	}

	private static void Select(DropDownList dd, string value)
	{
		ListItem listItem = dd.Items.FindByValue(value);
		if (listItem != null)
		{
			dd.SelectedValue = listItem.Value;
		}
	}

	private void AddScripts()
	{
		string text = SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.MultiPage_ErrorMessage_PostInProgress));
		string script = "\r\n\t\t        AttachEvent('submit', Sharepoint_CheckForExistingPost, document.forms[0]);\r\n\t\t        var PostInProgress = false;\r\n\t\t        function Sharepoint_CheckForExistingPost()\r\n\t\t        {\r\n\t\t\t        if(!Page_IsValid)\r\n\t\t\t\t        return;\r\n\t\t\t        if (PostInProgress) \r\n\t\t\t        {\r\n\t\t\t\t        event.returnValue = false;\r\n\t\t\t\t        window.status = '" + text + "';\r\n\t\t\t        }\r\n\t\t\t        else \r\n\t\t\t        {\r\n\t\t\t\t        PostInProgress = true;\r\n\t\t\t        }\r\n\t\t        }\r\n            ";
		SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "PageBaseCheckPostCheck", script);
		string script2 = "\r\nvar FilterBlockName = 'FilterBlockName';\r\nvar filterBlockCount = 0;        \r\nfilterBlockCount = document.getElementById('NoOfFiltersField').value;\r\n\r\nfor(var i = filterBlockCount; i < 5; ++i)\r\n{\r\n    document.all[FilterBlockName+i].style.display = 'none';\r\n}\r\n\r\nif(filterBlockCount == 0)\r\n{\r\n    document.all[FilterBlockName+0].style.display = '';\r\n    filterBlockCount = 1;\r\n    document.getElementById('NoOfFiltersField').value = filterBlockCount;\r\n}\r\n\r\nif(filterBlockCount < 2)\r\n{\r\n    document.getElementById('linkRemoveFilter').style.display = 'none';\r\n}\r\n\r\nelse if(filterBlockCount >= 5)\r\n{\r\n    filterBlockCount = 5;\r\n    document.getElementById('NoOfFiltersField').value = filterBlockCount;\r\n    document.getElementById('linkAddFilter').style.display = 'none';\r\n}    \r\n\r\nvar QueryBlockName = 'QueryBlockName';\r\nvar queryBlockCount = 0;\r\nqueryBlockCount = document.getElementById('NoOfQueriesField').value;\r\nfor(var i = queryBlockCount; i < 5; ++i)\r\n{\r\n    document.all[QueryBlockName+i].style.display = 'none';\r\n}\r\n\r\nvar queryCriteriaButton = document.getElementById('" + queryCriteria.ClientID + "');\t\r\nif(queryBlockCount == 0 && !queryCriteriaButton.disabled)\r\n{\r\n    document.all[QueryBlockName+0].style.display = '';\r\n    queryBlockCount = 1;\r\n    document.getElementById('NoOfQueriesField').value = queryBlockCount;\r\n}\r\n\r\nif(queryBlockCount < 2)\r\n{\r\n    document.getElementById('linkRemoveQuery').style.display = 'none';\r\n}\r\nelse if(queryBlockCount >= 5)\r\n{\r\n    queryBlockCount = 5;\r\n    document.getElementById('NoOfQueriesField').value = ueryBlockCount;\r\n    document.getElementById('linkAddQuery').style.display = 'none';\r\n}    \r\n\r\nif(queryCriteriaButton.disabled)\r\n{\r\n    document.getElementById('linkAddQuery').style.display = 'none';\r\n    document.getElementById('linkRemoveQuery').style.display = 'none';\r\n}\r\n\r\nfunction FilterChanged(event)\r\n{\r\n    var filterDropDown = event.srcElement || event.target;\r\n\tvar div = filterDropDown.parentNode;\r\n    var operatorDropDown = div.getElementsByTagName('SELECT')[1];\r\n\r\n    // remove existing operators. we can't use DOM methods because of an IE 6 bug\r\n    for(var i=operatorDropDown.options.length-1; i>=0; i--)\r\n    {\r\n        operatorDropDown.options[i] = null;\r\n    }\r\n\r\n    var filterName = filterDropDown.value;\r\n    var option;\r\n    if(filterName.indexOf('" + WCUtil.EcmaText(Filter.EncodeNamePrefix(FilterType.Wildcard)) + "') == 0)\r\n    {\r\n        option = new Option('" + WCUtil.EcmaText(LocStringId.MultiPage_Is_Equal_To) + "',\r\n                            '" + WCUtil.EcmaText(Filter.EncodeOperator(FilterOperator.Equals)) + "');\r\n        operatorDropDown.options.add(option);\r\n\r\n        option = new Option('" + WCUtil.EcmaText(LocStringId.MultiPage_Starts_With) + "',\r\n                            '" + WCUtil.EcmaText(Filter.EncodeOperator(FilterOperator.StartsWith)) + "');\r\n        operatorDropDown.options.add(option);\r\n\r\n        option = new Option('" + WCUtil.EcmaText(LocStringId.MultiPage_Ends_With) + "',\r\n                            '" + WCUtil.EcmaText(Filter.EncodeOperator(FilterOperator.EndsWith)) + "');\r\n        operatorDropDown.options.add(option);\r\n\r\n        option = new Option('" + WCUtil.EcmaText(LocStringId.MultiPage_Contains) + "',\r\n                            '" + WCUtil.EcmaText(Filter.EncodeOperator(FilterOperator.Contains)) + "');\r\n        operatorDropDown.options.add(option);\r\n    }\r\n    else if(filterName.indexOf('" + WCUtil.EcmaText(Filter.EncodeNamePrefix(FilterType.Equals)) + "') == 0)\r\n    {\r\n        option = new Option('" + WCUtil.EcmaText(LocStringId.MultiPage_Is_Equal_To) + "',\r\n                            '" + WCUtil.EcmaText(Filter.EncodeOperator(FilterOperator.Equals)) + "');\r\n        operatorDropDown.options.add(option);\r\n    }\r\n    else if(filterName.indexOf('" + WCUtil.EcmaText(Filter.EncodeNamePrefix(FilterType.NotEquals)) + "') == 0)\r\n    {\r\n        option = new Option('" + WCUtil.EcmaText(LocStringId.MultiPage_Not_Equal_To) + "',\r\n                            '" + WCUtil.EcmaText(Filter.EncodeOperator(FilterOperator.NotEquals)) + "');\r\n        operatorDropDown.options.add(option);\r\n    }\r\n    else if(filterName.indexOf('" + WCUtil.EcmaText(Filter.EncodeNamePrefix(FilterType.Less)) + "') == 0)\r\n    {\r\n        option = new Option('" + WCUtil.EcmaText(LocStringId.MultiPage_Less_Than) + "',\r\n                            '" + WCUtil.EcmaText(Filter.EncodeOperator(FilterOperator.Less)) + "');\r\n        operatorDropDown.options.add(option);\r\n    }\r\n    else if(filterName.indexOf('" + WCUtil.EcmaText(Filter.EncodeNamePrefix(FilterType.LessEq)) + "') == 0)\r\n    {\r\n        option = new Option('" + WCUtil.EcmaText(LocStringId.MultiPage_Less_Than_Or_Equal) + "',\r\n                            '" + WCUtil.EcmaText(Filter.EncodeOperator(FilterOperator.LessEq)) + "');\r\n        operatorDropDown.options.add(option);\r\n    }\r\n    else if(filterName.indexOf('" + WCUtil.EcmaText(Filter.EncodeNamePrefix(FilterType.Greater)) + "') == 0)\r\n    {\r\n        option = new Option('" + WCUtil.EcmaText(LocStringId.MultiPage_Greater_Than) + "',\r\n                            '" + WCUtil.EcmaText(Filter.EncodeOperator(FilterOperator.Greater)) + "');\r\n        operatorDropDown.options.add(option);\r\n    }\r\n    else if(filterName.indexOf('" + WCUtil.EcmaText(Filter.EncodeNamePrefix(FilterType.GreaterEq)) + "') == 0)\r\n    {\r\n        option = new Option('" + WCUtil.EcmaText(LocStringId.MultiPage_Greater_Than_Or_Equal) + "',\r\n                            '" + WCUtil.EcmaText(Filter.EncodeOperator(FilterOperator.GreaterEq)) + "');\r\n        operatorDropDown.options.add(option);\r\n    }\r\n\r\n    operatorDropDown.selectedIndex = 0;\r\n}\r\n\r\nfunction SetAllowUserQueriesState()\r\n{\r\n    var allowUserQueries = document.getElementById('" + allowUserQueries.ClientID + "');\t\r\n    var queryFromUser = document.getElementById('" + queryFromUser.ClientID + "');\t\r\n    allowUserQueries.disabled = queryFromUser.checked;\r\n    if(queryFromUser.checked)\r\n    {\r\n\t\tallowUserQueries.checked = true;\r\n    }\r\n}\r\n\r\nSetAllowUserQueriesState();\r\n";
		SPPageContentManager.RegisterStartupScript(Page, GetType(), "InitFilterBlocks", script2);
	}

	private void FillColumnsSection(IFieldCollection fieldsCollection)
	{
		CreateTableHeader();
		Hashtable hashtable = new Hashtable();
		foreach (IField item in fieldsCollection)
		{
			hashtable[item.Name] = item;
		}
		string[] array = new string[hashtable.Count];
		int num = 0;
		checked
		{
			foreach (string field3 in view.Fields)
			{
				IField field = (IField)hashtable[field3];
				if (field != null)
				{
					hashtable.Remove(field3);
					TableRow tableRow = new TableRow();
					TableCell tableCell = new TableCell();
					CheckBox checkBox = new CheckBox();
					checkBox.Checked = true;
					checkBox.ID = "IsDisplayed" + num;
					Label label = new Label();
					label.Text = WCUtil.Text(LocStringId.View_Display);
					label.Style[HtmlTextWriterStyle.Display] = "none";
					label.Attributes["for"] = checkBox.ClientID;
					label.AssociatedControlID = checkBox.ID;
					tableCell.Controls.Add(checkBox);
					tableCell.Controls.Add(label);
					tableCell.Style[HtmlTextWriterStyle.TextAlign] = "center";
					tableRow.Cells.Add(tableCell);
					TableCell tableCell2 = new TableCell();
					RadioButton radioButton = new RadioButton();
					radioButton.ID = "IsTitle" + num;
					radioButton.GroupName = "IsTitle";
					radioButton.Checked = view.TitleField == field3;
					Label label2 = new Label();
					label2.Text = WCUtil.Text(LocStringId.View_Title);
					label2.Style[HtmlTextWriterStyle.Display] = "none";
					label2.Attributes["for"] = radioButton.ClientID;
					label2.AssociatedControlID = radioButton.ID;
					tableCell2.Style[HtmlTextWriterStyle.TextAlign] = "center";
					tableCell2.Controls.Add(radioButton);
					tableCell2.Controls.Add(label2);
					tableRow.Cells.Add(tableCell2);
					TableCell tableCell3 = new TableCell();
					tableCell3.Text = SPHttpUtility.HtmlEncode(BdcUtility.GetLocalizedName(field));
					tableCell3.Style[HtmlTextWriterStyle.TextAlign] = "left";
					array[num] = field.Name;
					tableRow.Cells.Add(tableCell3);
					TableCell tableCell4 = new TableCell();
					DropDownList dropDownList = new DropDownList();
					dropDownList.Attributes.Add("onchange", "Reorder(this," + num + "," + array.Length + ")");
					dropDownList.ID = "Position" + num;
					dropDownList.ToolTip = WCUtil.Text(LocStringId.View_Position);
					for (int i = 1; i <= fieldsCollection.Count; i++)
					{
						dropDownList.Items.Add(new ListItem(i.ToString(NumberFormatInfo.CurrentInfo)));
					}
					dropDownList.SelectedIndex = num++;
					tableCell4.Style[HtmlTextWriterStyle.TextAlign] = "center";
					tableCell4.Controls.Add(dropDownList);
					tableRow.Cells.Add(tableCell4);
					columnTable.Rows.Add(tableRow);
				}
			}
			IField[] array2 = new IField[hashtable.Count];
			hashtable.Values.CopyTo(array2, 0);
			Array.Sort(array2, new FieldComparer());
			IField[] array3 = array2;
			foreach (IField field2 in array3)
			{
				TableRow tableRow2 = new TableRow();
				TableCell tableCell5 = new TableCell();
				CheckBox checkBox2 = new CheckBox();
				checkBox2.ID = "IsDisplayed" + num;
				checkBox2.Checked = false;
				tableCell5.Style[HtmlTextWriterStyle.TextAlign] = "center";
				tableCell5.Controls.Add(checkBox2);
				tableRow2.Cells.Add(tableCell5);
				TableCell tableCell6 = new TableCell();
				RadioButton radioButton2 = new RadioButton();
				radioButton2.ID = "IsTitle" + num;
				radioButton2.GroupName = "IsTitle";
				radioButton2.Checked = view.TitleField == field2.Name;
				tableCell6.Style[HtmlTextWriterStyle.TextAlign] = "center";
				tableCell6.Controls.Add(radioButton2);
				tableRow2.Cells.Add(tableCell6);
				TableCell tableCell7 = new TableCell();
				tableCell7.Style[HtmlTextWriterStyle.TextAlign] = "left";
				tableCell7.Text = SPHttpUtility.HtmlEncode(BdcUtility.GetLocalizedName(field2));
				array[num] = field2.Name;
				tableRow2.Cells.Add(tableCell7);
				TableCell tableCell8 = new TableCell();
				DropDownList dropDownList2 = new DropDownList();
				dropDownList2.Attributes.Add("onchange", "Reorder(this," + num + "," + array.Length + ")");
				dropDownList2.ID = "Position" + num;
				for (int k = 1; k <= fieldsCollection.Count; k++)
				{
					dropDownList2.Items.Add(new ListItem(k.ToString(NumberFormatInfo.CurrentInfo)));
				}
				dropDownList2.SelectedIndex = num++;
				tableCell8.Style[HtmlTextWriterStyle.TextAlign] = "center";
				tableCell8.Controls.Add(dropDownList2);
				tableRow2.Cells.Add(tableCell8);
				columnTable.Rows.Add(tableRow2);
			}
			ViewState["fieldNames"] = array;
		}
	}

	private void FillQuerySection()
	{
		QuerySectionDescription.Text = GetStringWithSystemName(LocStringId.BusinessDataEditView_QueryDescription_Text);
		if (view.QueryValues.Count == 0)
		{
			if (view.RetrieveAllItems)
			{
				queryFromUser.Checked = false;
				queryCriteria.Checked = false;
				queryAllItems.Checked = true;
			}
			else
			{
				queryFromUser.Checked = true;
				queryCriteria.Checked = false;
				queryAllItems.Checked = false;
			}
		}
		else
		{
			queryCriteria.Checked = true;
			queryFromUser.Checked = false;
			queryAllItems.Checked = false;
		}
		allowUserQueries.Checked = view.AllowUserQueries;
		allowUserQueries.Text = StringResourceManager.GetString(LocStringId.BusinessDataEditView_AllowUserQueries_Text);
		queryCriteria.Attributes["OnClick"] = "SetAllowUserQueriesState();";
		queryFromUser.Attributes["OnClick"] = "SetAllowUserQueriesState();";
		queryAllItems.Attributes["OnClick"] = "SetAllowUserQueriesState();";
		PopulateQueryFilterSection();
		if (Microsoft.Office.Server.Administration.UserProfileService.IsEnabled)
		{
			PopulateUserProfileSection();
		}
	}

	private void PopulateQueryFilterSection()
	{
		bool flag = false;
		checked
		{
			foreach (IFilter item in CurrentFilterCollection)
			{
				for (int i = 0; i < 5; i++)
				{
					bool flag2 = BdcUtility.CheckPropertyValue(item.FilterDescriptor, "CaseSensitive", typeof(bool), true);
					string text = BdcUtility.GetLocalizedName(item);
					FilterType type;
					if (item is WildcardFilter)
					{
						if (flag2)
						{
							text += WCUtil.Text(htmlEncode: false, LocStringId.BusinessDataListWebPart_Case_Sensitive);
						}
						type = FilterType.Wildcard;
					}
					else
					{
						if (!(item is ComparisonFilter))
						{
							continue;
						}
						if (flag2)
						{
							text += WCUtil.Text(htmlEncode: false, LocStringId.BusinessDataListWebPart_Case_Sensitive);
						}
						type = BusinessDataListWebPart.GetComparisonFilterType((ComparisonFilter)item);
					}
					queryFilters[i].Items.Add(new ListItem(text, Filter.EncodeName(item.FilterDescriptor.Name, type)));
					flag = true;
				}
			}
			if (!flag)
			{
				queryAllItems.Checked = true;
				queryCriteria.Checked = false;
				queryFromUser.Checked = false;
				allowUserQueries.Enabled = false;
				queryCriteria.Enabled = false;
				queryFromUser.Enabled = false;
				allowUserQueries.Enabled = false;
			}
			for (int j = 0; j < 5; j++)
			{
				queryFilters[j].Attributes["OnChange"] = "FilterChanged(event);";
			}
			for (int k = 0; k < view.QueryValues.Count; k++)
			{
				Select(queryFilters[k], view.QueryValues[k].EncodedName);
			}
		}
	}

	private static void PopulateOperatorSection(DropDownList[] operators)
	{
		for (int i = 0; i < operators.Length; i = checked(i + 1))
		{
			operators[i].Items.Add(new ListItem(WCUtil.Text(htmlEncode: false, LocStringId.MultiPage_Is_Equal_To), Filter.EncodeOperator(FilterOperator.Equals)));
			operators[i].Items.Add(new ListItem(WCUtil.Text(htmlEncode: false, LocStringId.MultiPage_Not_Equal_To), Filter.EncodeOperator(FilterOperator.NotEquals)));
			operators[i].Items.Add(new ListItem(WCUtil.Text(htmlEncode: false, LocStringId.MultiPage_Less_Than), Filter.EncodeOperator(FilterOperator.Less)));
			operators[i].Items.Add(new ListItem(WCUtil.Text(htmlEncode: false, LocStringId.MultiPage_Less_Than_Or_Equal), Filter.EncodeOperator(FilterOperator.LessEq)));
			operators[i].Items.Add(new ListItem(WCUtil.Text(htmlEncode: false, LocStringId.MultiPage_Greater_Than), Filter.EncodeOperator(FilterOperator.Greater)));
			operators[i].Items.Add(new ListItem(WCUtil.Text(htmlEncode: false, LocStringId.MultiPage_Greater_Than_Or_Equal), Filter.EncodeOperator(FilterOperator.GreaterEq)));
			operators[i].Items.Add(new ListItem(WCUtil.Text(htmlEncode: false, LocStringId.MultiPage_Starts_With), Filter.EncodeOperator(FilterOperator.StartsWith)));
			operators[i].Items.Add(new ListItem(WCUtil.Text(htmlEncode: false, LocStringId.MultiPage_Ends_With), Filter.EncodeOperator(FilterOperator.EndsWith)));
			operators[i].Items.Add(new ListItem(WCUtil.Text(htmlEncode: false, LocStringId.MultiPage_Contains), Filter.EncodeOperator(FilterOperator.Contains)));
		}
	}

	private void PopulateUserProfileSection()
	{
		for (int i = 0; i < 5; i = checked(i + 1))
		{
			if (userProfile == null)
			{
				continue;
			}
			ArrayList arrayList = new ArrayList();
			foreach (ProfileSubtypeProperty property in userProfile.Properties)
			{
				if (!property.CoreProperty.IsMultivalued)
				{
					arrayList.Add(property.Name);
				}
			}
			arrayList.Sort();
			foreach (string item in arrayList)
			{
				queryProfileProperties[i].Items.Add(new ListItem(SPHttpUtility.HtmlEncode(item), item));
			}
		}
	}

	private void UpdateQueryOperatorSection()
	{
		checked
		{
			for (int i = 0; i < 5; i++)
			{
				Filter filter = (string.IsNullOrEmpty(queryFilters[i].SelectedValue) ? null : Filter.FromEncoded(queryFilters[i].SelectedValue));
				queryOperators[i].EnableViewState = false;
				BusinessDataListWebPart.PopulateFilterOperators(queryOperators[i], filter);
			}
			for (int j = 0; j < view.QueryValues.Count; j++)
			{
				queryOperators[j].SelectedValue = Filter.EncodeOperator(view.QueryValues[j].Operator);
				if (view.QueryValues[j].IsValueProfileProperty)
				{
					string text = view.QueryValues[j].Value;
					if (text.StartsWith(BusinessDataListWebPart.UserProfileQueryPrefix, StringComparison.CurrentCultureIgnoreCase))
					{
						text = text.Substring(BusinessDataListWebPart.UserProfileQueryPrefix.Length).TrimStart();
					}
					queryProfileProperties[j].SelectedValue = text;
					queryProfileProperty[j].Checked = true;
				}
				else
				{
					queryValueTxt[j].Text = view.QueryValues[j].Value.ToString();
					queryValue[j].Checked = true;
				}
			}
		}
	}

	private string GetStringWithSystemName(LocStringId lsid)
	{
		return WCUtil.Text(false, lsid, SPHttpUtility.HtmlEncode(BdcUtility.GetLocalizedName(entity.GetLobSystem())));
	}

	private void FillItemLimitSection()
	{
		ItemLimitDescription.Text = GetStringWithSystemName(LocStringId.BusinessDataEditView_ItemLimit_Text);
		bool flag = false;
		foreach (IFilter item in CurrentFilterCollection)
		{
			if (item is LimitFilter)
			{
				flag = true;
			}
		}
		if (view.AllowItemLimiting && flag)
		{
			allowLimit.Checked = true;
			textItemLimit.Text = view.MaxItems.ToString(NumberFormatInfo.CurrentInfo);
			return;
		}
		noLimit.Checked = true;
		if (!flag)
		{
			allowLimit.Enabled = false;
			textItemLimit.Enabled = false;
		}
	}

	private void FillFilterSection(IFieldCollection fieldsCollection)
	{
		FilterSectionDescription.Text = GetStringWithSystemName(LocStringId.BusinessDataEditView_FilterDescription_Text);
		if (view.FilterValues.Count == 0)
		{
			filterFromUser.Checked = true;
			filterCriteria.Checked = false;
		}
		else
		{
			filterFromUser.Checked = false;
			filterCriteria.Checked = true;
		}
		checked
		{
			foreach (IField item in fieldsCollection)
			{
				string localizedName = BdcUtility.GetLocalizedName(item);
				for (int i = 0; i < 5; i++)
				{
					filterFilters[i].Items.Add(new ListItem(localizedName, Filter.EncodeName(item.Name, FilterType.Wildcard)));
				}
				firstColumn.Items.Add(new ListItem(localizedName, item.Name));
				secondColumn.Items.Add(new ListItem(localizedName, item.Name));
			}
			for (int j = 0; j < view.FilterValues.Count; j++)
			{
				Select(filterFilters[j], view.FilterValues[j].EncodedName);
			}
			PopulateOperatorSection(filterOperators);
			for (int k = 0; k < view.FilterValues.Count; k++)
			{
				filterOperators[k].SelectedValue = Filter.EncodeOperator(view.FilterValues[k].Operator);
				filterValueTxt[k].Text = view.FilterValues[k].Value;
			}
		}
	}

	private void FillPagingSection()
	{
		if (view.AllowPaging)
		{
			allowPaging.Checked = true;
			textPageLimit.Text = view.MaxItemsInPage.ToString(NumberFormatInfo.CurrentInfo);
		}
		else
		{
			noPaging.Checked = true;
		}
	}

	private void FillTableHeaderPointers()
	{
		TableRow tableRow = columnTable.Rows[0];
		checked
		{
			for (int i = 1; i < columnTable.Rows.Count; i++)
			{
				TableRow tableRow2 = columnTable.Rows[i];
				for (int j = 0; j < tableRow2.Cells.Count; j++)
				{
					tableRow2.Cells[j].Attributes.Add("headers", tableRow.Cells[j].ClientID);
				}
			}
		}
	}
}
