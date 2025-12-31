using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Web.UI.WebControls;
using System.Xml.Serialization;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class BusinessDataDetailsToolPart : BusinessDataToolPart
{
	protected const string FROMQUERY = "FromQuery";

	protected const string FROMTEXTBOX = "FromTextBox";

	private const string ITEMIDTEXTID = "BdtpItemIDTextBox";

	private const string ViewKey = "CurrentView";

	public static string ToolpartQualifier = "BdcToolPart";

	public static string SelectedActionsField = ToolpartQualifier + "SelectedActions";

	public static string SelectedFieldsField = ToolpartQualifier + "SelectedFields";

	protected DropDownList viewsDropDown;

	protected RadioButtonList itemRadioButtons;

	protected TextBoxLoc itemIDTextBox;

	protected Button editFieldsButton;

	protected Button editActionsButton;

	protected CheckBox displayNewActions;

	protected CheckBox shouldDisplayStreamData;

	private IList<string> selectedActions;

	private IList<string> selectedFields;

	private Label chooseFieldsLabel;

	private Label chooseActionsLabel;

	private string CurrentViewName
	{
		get
		{
			string result = string.Empty;
			if (viewsDropDown.SelectedIndex > 0)
			{
				result = viewsDropDown.SelectedValue;
			}
			return result;
		}
	}

	public BusinessDataDetailsToolPart()
	{
		Title = StringResourceManager.GetString(LocStringId.BusinessDataDetailsToolPart_Title_Text);
	}

	public override void ApplyChanges()
	{
		try
		{
			base.ApplyChanges();
			if (associatedWebPart.BdcEntity != null)
			{
				SaveView();
				SaveFields();
				SaveActions();
				SaveItem();
			}
			AddDataSourceMarkup();
		}
		catch (MetadataException ex)
		{
			ULS.SendExceptionTag(930115381u, ULSCat.msoulscat_SPS_BusinessData, ex);
		}
	}

	protected override void CreateChildControls()
	{
		try
		{
			associatedWebPart = (BusinessDataDetailsWebPart)base.ParentToolPane.SelectedWebPart;
			base.CreateChildControls();
			AddViewDropDown();
			AddItemPicker();
			AddDisplayAnimationOption();
			AddFieldsPicker();
			AddActionsPicker();
		}
		catch (MetadataObjectNotFoundException ex)
		{
			ULS.SendTraceTag(947206009u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex.ToString());
		}
		catch (MetadataException ex2)
		{
			ULS.SendTraceTag(947206010u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex2.ToString());
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		try
		{
			base.OnLoad(e);
			string value = SPRequestParameterUtility.GetValue<string>(Page.Request, SelectedFieldsField, SPRequestParameterSource.Form);
			if (!string.IsNullOrEmpty(value))
			{
				StringReader textReader = new StringReader(value);
				selectedFields = (List<string>)new XmlSerializer(typeof(List<string>)).Deserialize(textReader);
			}
			else
			{
				selectedFields = ((BusinessDataDetailsWebPart)associatedWebPart).Fields;
			}
			string value2 = SPRequestParameterUtility.GetValue<string>(Page.Request, SelectedActionsField, SPRequestParameterSource.Form);
			if (!string.IsNullOrEmpty(value2))
			{
				StringReader textReader2 = new StringReader(value2);
				selectedActions = (List<string>)new XmlSerializer(typeof(List<string>)).Deserialize(textReader2);
			}
			else
			{
				selectedActions = ((BusinessDataDetailsWebPart)associatedWebPart).SelectedActions;
			}
			if (entityPicker != null)
			{
				DisplayPickerOrConnectionMessage();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(930115384u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception in BusinessDataDetailsToolPart::OnLoad:" + ex.ToString());
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		try
		{
			DisplayPickerOrConnectionMessage();
			PopulateViewDropdown();
			shouldDisplayStreamData.Visible = DoesEntityHaveStreamableFields();
			IEntity entity = GetEntity();
			editActionsButton.Enabled = entity != null;
			editFieldsButton.Enabled = entity != null;
			if (entity != null)
			{
				AddPickerOnClick(editActionsButton, SelectedActionsField, "Action", null);
				string optionalParameters = null;
				if (viewsDropDown.SelectedIndex > 0)
				{
					optionalParameters = "&View=" + viewsDropDown.SelectedValue;
				}
				AddPickerOnClick(editFieldsButton, SelectedFieldsField, "Field", optionalParameters);
				if (string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(Page.Request, SelectedFieldsField, SPRequestParameterSource.Form)) && (selectedFields == null || selectedFields.Count == 0))
				{
					selectedFields = GetDefaultFields();
					if (selectedFields == null)
					{
						selectedFields = new List<string>();
					}
				}
				if (string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(Page.Request, SelectedActionsField, SPRequestParameterSource.Form)) && (selectedActions == null || selectedActions.Count == 0))
				{
					selectedActions = GetAllActionsForEntity(entity);
				}
				XmlSerializer xmlSerializer = new XmlSerializer(selectedActions.GetType());
				StringWriter stringWriter = new StringWriter(CultureInfo.CurrentCulture);
				xmlSerializer.Serialize(stringWriter, selectedActions);
				SPPageContentManager.RegisterHiddenField(Page, SelectedActionsField, stringWriter.ToString());
				xmlSerializer = new XmlSerializer(selectedFields.GetType());
				stringWriter = new StringWriter(CultureInfo.CurrentCulture);
				xmlSerializer.Serialize(stringWriter, selectedFields);
				SPPageContentManager.RegisterHiddenField(Page, SelectedFieldsField, stringWriter.ToString());
			}
			base.OnPreRender(e);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(930115385u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception in BusinessDataDetailsToolPart::OnPreRender:" + ex.ToString());
		}
	}

	protected override void OnEntityChanged(object sender, EventArgs e)
	{
		base.OnEntityChanged(sender, e);
		IEntity entity = GetEntity();
		selectedActions = GetAllActionsForEntity(entity);
		ResetFields();
		ViewState["CurrentView"] = null;
		XmlSerializer xmlSerializer = new XmlSerializer(selectedActions.GetType());
		StringWriter stringWriter = new StringWriter(CultureInfo.CurrentCulture);
		xmlSerializer.Serialize(stringWriter, selectedActions);
		SPPageContentManager.RegisterHiddenField(Page, SelectedActionsField, stringWriter.ToString());
	}

	protected void AddFieldsPicker()
	{
		editFieldsButton = new Button();
		editFieldsButton.CssClass = "UserButton";
		editFieldsButton.Text = StringResourceManager.GetString(LocStringId.BusinessDataDetailsToolPart_Choose);
		chooseFieldsLabel = new Label();
		chooseFieldsLabel.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.BusinessDataDetailsToolPart_Choose_Fields));
		shouldDisplayStreamData = new CheckBox();
		shouldDisplayStreamData.Text = SPHttpUtility.NoEncode(StringResourceManager.GetString(LocStringId.BusinessDataDetailsToolPart_Display_Streamable_Fields));
		shouldDisplayStreamData.Checked = ((BusinessDataDetailsWebPart)associatedWebPart).ShouldDisplayStreamData;
		AddToolPaneControl(StringResourceManager.GetString(LocStringId.BusinessDataDetailsToolPart_Fields), null, true, chooseFieldsLabel, editFieldsButton, shouldDisplayStreamData);
		chooseFieldsLabel.AssociatedControlID = editFieldsButton.ID;
	}

	protected void AddActionsPicker()
	{
		editActionsButton = new Button();
		editActionsButton.CssClass = "UserButton";
		editActionsButton.Text = StringResourceManager.GetString(LocStringId.BusinessDataDetailsToolPart_Choose);
		chooseActionsLabel = new Label();
		chooseActionsLabel.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.BusinessDataDetailsToolPart_Choose_Actions));
		displayNewActions = new CheckBox();
		displayNewActions.Text = SPHttpUtility.NoEncode(StringResourceManager.GetString(LocStringId.BusinessDataToolPart_Display_Actions));
		displayNewActions.Checked = ((BusinessDataDetailsWebPart)associatedWebPart).DisplayNewActions;
		AddToolPaneControl(StringResourceManager.GetString(LocStringId.BusinessDataDetailsToolPart_Actions), null, true, chooseActionsLabel, editActionsButton, displayNewActions);
		chooseActionsLabel.AssociatedControlID = editActionsButton.ID;
	}

	protected void AddItemOption()
	{
		itemIDTextBox = new TextBoxLoc();
		itemIDTextBox.ID = "BdtpItemIDTextBox";
		itemIDTextBox.Text = ((BusinessDataDetailsWebPart)associatedWebPart).ItemID;
		AddToolPaneControl(StringResourceManager.GetString(LocStringId.BusinessDataToolPart_Item_Text), null, true, itemIDTextBox);
	}

	protected override void AddEntityPickerValidators(Microsoft.SharePoint.WebControls.EntityPicker entityPicker)
	{
		base.AddEntityPickerValidators(entityPicker);
		base.entityPicker.AddBdcAccessorMatchValidator(BdcUtility.BdcAccessorMatchValidators.ValidateFindSpecificExistence);
	}

	protected override string GetItemId()
	{
		BusinessDataDetailsWebPart businessDataDetailsWebPart = (BusinessDataDetailsWebPart)associatedWebPart;
		return businessDataDetailsWebPart.ItemID;
	}

	protected override IFieldCollection GetViewFields()
	{
		if (string.IsNullOrEmpty(CurrentViewName))
		{
			return GetEntity().GetDefaultSpecificFinderView().Fields;
		}
		return GetEntity().GetSpecificFinderView(CurrentViewName).Fields;
	}

	protected override void SetDataSourceMarkupProperties(Microsoft.SharePoint.WebControls.BdcDataSource bdcDataSource)
	{
		base.SetDataSourceMarkupProperties(bdcDataSource);
		bdcDataSource.SpecificFinderName = ((BusinessDataDetailsWebPart)associatedWebPart).SpecificFinderName;
		bdcDataSource.Mode = Microsoft.SharePoint.WebControls.BdcDataSourceMode.Item;
	}

	internal IList<string> GetDefaultFields()
	{
		List<string> list = null;
		IEntity entity = GetEntity();
		if (entity != null)
		{
			list = new List<string>();
			try
			{
				IFieldCollection viewFields = GetViewFields();
				foreach (IField item in viewFields)
				{
					if (BdcUtility.ShouldDisplayFieldByDefault(item, "HideInItemWebPartByDefault"))
					{
						list.Add(item.Name);
					}
				}
			}
			catch (MetadataException ex)
			{
				ULS.SendTraceTag(926508651u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception in BusinessDataDetailsToolPart.GetDefaultFields: " + ex.ToString());
			}
		}
		return list;
	}

	private void SaveView()
	{
		BusinessDataDetailsWebPart businessDataDetailsWebPart = (BusinessDataDetailsWebPart)associatedWebPart;
		if (!shouldRegenerateView)
		{
			shouldRegenerateView = !BdcUtility.AreStringsEquivalent(businessDataDetailsWebPart.SpecificFinderName, CurrentViewName);
		}
		businessDataDetailsWebPart.SpecificFinderName = CurrentViewName;
	}

	private void SaveFields()
	{
		BusinessDataDetailsWebPart businessDataDetailsWebPart = (BusinessDataDetailsWebPart)associatedWebPart;
		IList<string> fields = businessDataDetailsWebPart.Fields;
		List<string> list = null;
		string value = SPRequestParameterUtility.GetValue<string>(Page.Request, SelectedFieldsField, SPRequestParameterSource.Form);
		if (!string.IsNullOrEmpty(value))
		{
			StringReader textReader = new StringReader(value);
			list = (List<string>)new XmlSerializer(typeof(List<string>)).Deserialize(textReader);
		}
		if (!shouldRegenerateView)
		{
			if (fields == null)
			{
				if (list != null)
				{
					shouldRegenerateView = true;
				}
			}
			else if (list == null)
			{
				shouldRegenerateView = true;
			}
			if (!shouldRegenerateView && fields != null && list != null)
			{
				if (fields.Count != list.Count)
				{
					shouldRegenerateView = true;
				}
				else
				{
					for (int i = 0; i < fields.Count; i = checked(i + 1))
					{
						if (!string.Equals(fields[i], list[i], StringComparison.Ordinal))
						{
							shouldRegenerateView = true;
							break;
						}
					}
				}
			}
		}
		if (!shouldRegenerateView)
		{
			shouldRegenerateView = businessDataDetailsWebPart.ShouldDisplayStreamData != shouldDisplayStreamData.Checked;
		}
		businessDataDetailsWebPart.Fields = list;
		businessDataDetailsWebPart.DeselectedFields.Clear();
		Hashtable hashtable = new Hashtable();
		IFieldCollection viewFields = GetViewFields();
		foreach (IField item2 in viewFields)
		{
			hashtable[item2.Name] = item2;
		}
		foreach (string field in businessDataDetailsWebPart.Fields)
		{
			hashtable.Remove(field);
		}
		foreach (string key in hashtable.Keys)
		{
			businessDataDetailsWebPart.DeselectedFields.Add(key);
		}
		businessDataDetailsWebPart.ShouldDisplayStreamData = shouldDisplayStreamData.Checked;
		if (businessDataDetailsWebPart.Fields == null && !businessDataDetailsWebPart.ShouldDisplayStreamData)
		{
			businessDataDetailsWebPart.Xsl = null;
		}
		else if (shouldRegenerateView)
		{
			businessDataDetailsWebPart.Xsl = BusinessDataWebPartXsl.GetDetailsXsl(businessDataDetailsWebPart.Xsl, businessDataDetailsWebPart, fields);
		}
	}

	private void SaveActions()
	{
		BusinessDataDetailsWebPart businessDataDetailsWebPart = (BusinessDataDetailsWebPart)associatedWebPart;
		string value = SPRequestParameterUtility.GetValue<string>(Page.Request, SelectedActionsField, SPRequestParameterSource.Form);
		if (!string.IsNullOrEmpty(value))
		{
			StringReader textReader = new StringReader(value);
			businessDataDetailsWebPart.SelectedActions = (List<string>)new XmlSerializer(typeof(List<string>)).Deserialize(textReader);
		}
		else
		{
			businessDataDetailsWebPart.SelectedActions.Clear();
		}
		businessDataDetailsWebPart.DisplayNewActions = displayNewActions.Checked;
		businessDataDetailsWebPart.DeselectedActions.Clear();
		foreach (IAction value2 in GetEntity().GetActions().Values)
		{
			if (!businessDataDetailsWebPart.SelectedActions.Contains(value2.Name))
			{
				businessDataDetailsWebPart.DeselectedActions.Add(value2.Name);
			}
		}
	}

	private void SaveItem()
	{
		try
		{
			BusinessDataDetailsWebPart businessDataDetailsWebPart = (BusinessDataDetailsWebPart)associatedWebPart;
			itemPicker.Validate();
			if (itemPicker.Entities.Count > 0)
			{
				PickerEntity pickerEntity = (PickerEntity)itemPicker.Entities[0];
				if (pickerEntity.IsResolved && pickerEntity.EntityData != null)
				{
					businessDataDetailsWebPart.ItemID = pickerEntity.Key;
				}
				else
				{
					businessDataDetailsWebPart.ItemID = null;
				}
			}
			else
			{
				businessDataDetailsWebPart.ItemID = null;
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(947206008u, ULSCat.msoulscat_SPS_BusinessData, ex);
		}
	}

	private IList<string> GetAllActionsForEntity(IEntity entity)
	{
		List<string> list = new List<string>();
		if (entity != null)
		{
			INamedActionDictionary actions = entity.GetActions();
			foreach (IAction value in actions.Values)
			{
				list.Add(value.Name);
			}
		}
		return list;
	}

	private void AddViewDropDown()
	{
		viewsDropDown = new DropDownList();
		viewsDropDown.AutoPostBack = true;
		viewsDropDown.SelectedIndexChanged += ViewChanged;
		AddToolPaneControl(StringResourceManager.GetString(LocStringId.BusinessDataDetailsToolPart_ViewLabel_Text), null, true, viewsDropDown);
	}

	private void PopulateViewDropdown()
	{
		viewsDropDown.Items.Clear();
		IEntity entity = GetEntity();
		if (entity == null)
		{
			return;
		}
		string name = entity.GetDefaultSpecificFinderView().Name;
		string localizedName = BdcUtility.GetLocalizedName(entity.GetMethodInstance(name, MethodInstanceType.SpecificFinder));
		viewsDropDown.Items.Add(new ListItem(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.BusinessDataDetailsToolPart_DefaultView_Text), new object[1] { localizedName }), name));
		INamedMethodInstanceDictionary methodInstances = entity.GetMethodInstances(MethodInstanceType.SpecificFinder);
		viewsDropDown.SelectedIndex = 0;
		foreach (IMethodInstance value in methodInstances.Values)
		{
			if (!string.Equals(value.Name, name, StringComparison.Ordinal))
			{
				string localizedName2 = BdcUtility.GetLocalizedName(value);
				viewsDropDown.Items.Add(new ListItem(localizedName2, value.Name));
				BusinessDataDetailsWebPart businessDataDetailsWebPart = (BusinessDataDetailsWebPart)associatedWebPart;
				if (string.Equals(businessDataDetailsWebPart.SpecificFinderName, value.Name, StringComparison.Ordinal))
				{
					viewsDropDown.SelectedIndex = checked(viewsDropDown.Items.Count - 1);
				}
			}
		}
		if (ViewState["CurrentView"] != null)
		{
			viewsDropDown.SelectedValue = (string)ViewState["CurrentView"];
		}
	}

	private void ViewChanged(object sender, EventArgs e)
	{
		ResetFields();
		ViewState["CurrentView"] = viewsDropDown.SelectedValue;
	}

	private void ResetFields()
	{
		selectedFields = GetDefaultFields();
		if (selectedFields == null)
		{
			selectedFields = new List<string>();
		}
		XmlSerializer xmlSerializer = new XmlSerializer(selectedFields.GetType());
		StringWriter stringWriter = new StringWriter(CultureInfo.CurrentCulture);
		xmlSerializer.Serialize(stringWriter, selectedFields);
		SPPageContentManager.RegisterHiddenField(Page, SelectedFieldsField, stringWriter.ToString());
	}
}
