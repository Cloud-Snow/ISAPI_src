using System;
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
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class BusinessDataActionsToolPart : BusinessDataToolPart
{
	private const string STYLEDROPDOWNID = "style";

	private const int MaxTextBoxLen = 50;

	private const int MaxActionNameLen = 20;

	public static string ToolpartQualifier = "BdcActionToolPart";

	public static string SelectedActionsField = ToolpartQualifier + "SelectedActions";

	public static string SelectedFieldsField = ToolpartQualifier + "SelectedFields";

	protected Button editActionsButton;

	protected CheckBox displayNewActions;

	protected DropDownListLoc styleDropDownlist;

	private Label chooseActionsLabel;

	private IList<string> selectedActions;

	private bool hasParameterizedActions;

	protected override string TitleFormatString => StringResourceManager.GetString(LocStringId.BusinessDataActionsToolPart_TitleFormatString_Text);

	public BusinessDataActionsToolPart()
	{
		Title = StringResourceManager.GetString(LocStringId.BusinessDataActionsToolPart_Title_Text);
	}

	public override void ApplyChanges()
	{
		try
		{
			base.ApplyChanges();
			if (associatedWebPart.BdcEntity != null)
			{
				SaveStyle();
				SaveActions();
				SaveItem();
				((BusinessDataActionsWebPart)associatedWebPart).HasParameterizedActions = hasParameterizedActions;
			}
		}
		catch (Exception ex)
		{
			BusinessDataToolPart.LogException(ex, "ApplyChanges");
			throw new WebPartPageUserException(StringResourceManager.GetString(LocStringId.BdcClients_MetaData_Error));
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		try
		{
			base.OnLoad(e);
			string value = SPRequestParameterUtility.GetValue<string>(Page.Request, SelectedActionsField, SPRequestParameterSource.Form);
			if (!string.IsNullOrEmpty(value))
			{
				StringReader textReader = new StringReader(value);
				selectedActions = (IList<string>)new XmlSerializer(typeof(List<string>)).Deserialize(textReader);
			}
			else
			{
				selectedActions = ((BusinessDataActionsWebPart)associatedWebPart).DisplayedActions;
			}
			if (entityPicker != null)
			{
				DisplayPickerOrConnectionMessage();
			}
		}
		catch (Exception ex)
		{
			BusinessDataToolPart.LogException(ex, "OnLoad");
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		try
		{
			DisplayPickerOrConnectionMessage();
			IEntity entity = GetEntity();
			editActionsButton.Enabled = entity != null;
			if (entity != null)
			{
				AddPickerOnClick(editActionsButton, SelectedActionsField, "Action", null);
				if (string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(Page.Request, SelectedActionsField, SPRequestParameterSource.Form)) && (selectedActions == null || selectedActions.Count == 0))
				{
					selectedActions = GetAllActionsForEntity(entity);
				}
				XmlSerializer xmlSerializer = new XmlSerializer(selectedActions.GetType());
				StringWriter stringWriter = new StringWriter(CultureInfo.CurrentCulture);
				xmlSerializer.Serialize(stringWriter, selectedActions);
				SPPageContentManager.RegisterHiddenField(Page, SelectedActionsField, stringWriter.ToString());
			}
			base.OnPreRender(e);
		}
		catch (Exception ex)
		{
			BusinessDataToolPart.LogException(ex, "OnPreRender");
		}
	}

	protected override void CreateChildControls()
	{
		try
		{
			associatedWebPart = (BusinessDataActionsWebPart)base.ParentToolPane.SelectedWebPart;
			base.CreateChildControls();
			AddItemPicker();
			AddActionsPicker();
			AddStyleOption();
		}
		catch (MetadataObjectNotFoundException ex)
		{
			BusinessDataToolPart.LogException(ex, "CreateChildControls");
		}
		catch (MetadataException ex2)
		{
			BusinessDataToolPart.LogException(ex2, "CreateChildControls");
		}
	}

	protected override string GetItemId()
	{
		BusinessDataActionsWebPart businessDataActionsWebPart = (BusinessDataActionsWebPart)associatedWebPart;
		return businessDataActionsWebPart.ItemID;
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
		displayNewActions.Checked = ((BusinessDataActionsWebPart)associatedWebPart).DisplayNewActions;
		AddToolPaneControl(StringResourceManager.GetString(LocStringId.BusinessDataDetailsToolPart_Actions), null, true, chooseActionsLabel, editActionsButton, displayNewActions);
		chooseActionsLabel.AssociatedControlID = editActionsButton.ID;
	}

	private void AddStyleOption()
	{
		styleDropDownlist = new DropDownListLoc();
		styleDropDownlist.ID = "style";
		styleDropDownlist.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.BusinessDataActionsToolPart_Bulleted_List_Text)));
		styleDropDownlist.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.BusinessDataActionsToolPart_List_Text)));
		styleDropDownlist.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.BusinessDataActionsToolPart_Action_Bar_Text)));
		styleDropDownlist.SelectedIndex = (int)((BusinessDataActionsWebPart)associatedWebPart).DisplayStyle;
		AddToolPaneControl(StringResourceManager.GetString(LocStringId.BusinessDataActionsToolPart_Style_Text), null, true, styleDropDownlist);
	}

	private void SaveStyle()
	{
		((BusinessDataActionsWebPart)associatedWebPart).DisplayStyle = (StyleType)styleDropDownlist.SelectedIndex;
	}

	private void SaveActions()
	{
		BusinessDataActionsWebPart businessDataActionsWebPart = (BusinessDataActionsWebPart)associatedWebPart;
		string value = SPRequestParameterUtility.GetValue<string>(Page.Request, SelectedActionsField, SPRequestParameterSource.Form);
		if (!string.IsNullOrEmpty(value))
		{
			StringReader textReader = new StringReader(value);
			businessDataActionsWebPart.SelectedActions = (List<string>)new XmlSerializer(typeof(List<string>)).Deserialize(textReader);
		}
		else
		{
			businessDataActionsWebPart.SelectedActions.Clear();
		}
		businessDataActionsWebPart.DisplayNewActions = displayNewActions.Checked;
		businessDataActionsWebPart.DeselectedActions.Clear();
		INamedActionDictionary actions = GetEntity().GetActions();
		foreach (IAction value2 in actions.Values)
		{
			if (businessDataActionsWebPart.SelectedActions.Contains(value2.Name))
			{
				if (!hasParameterizedActions && value2.GetActionParameters().Count > 0)
				{
					hasParameterizedActions = true;
				}
			}
			else
			{
				businessDataActionsWebPart.DeselectedActions.Add(value2.Name);
			}
		}
	}

	private void SaveItem()
	{
		BusinessDataActionsWebPart businessDataActionsWebPart = (BusinessDataActionsWebPart)associatedWebPart;
		itemPicker.Validate();
		if (itemPicker.Entities.Count > 0)
		{
			PickerEntity pickerEntity = (PickerEntity)itemPicker.Entities[0];
			if (pickerEntity.IsResolved && pickerEntity.EntityData != null)
			{
				ULS.SendTraceTag(925989480u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "BusinessDataActionsToolPart::SaveItem setting key to " + pickerEntity.Key);
				businessDataActionsWebPart.ItemID = pickerEntity.Key;
			}
			else
			{
				businessDataActionsWebPart.ItemID = null;
			}
		}
		else
		{
			businessDataActionsWebPart.ItemID = null;
		}
	}

	protected override void OnEntityChanged(object sender, EventArgs e)
	{
		base.OnEntityChanged(sender, e);
		IEntity entity = GetEntity();
		selectedActions = GetAllActionsForEntity(entity);
		XmlSerializer xmlSerializer = new XmlSerializer(selectedActions.GetType());
		StringWriter stringWriter = new StringWriter(CultureInfo.CurrentCulture);
		xmlSerializer.Serialize(stringWriter, selectedActions);
		SPPageContentManager.RegisterHiddenField(Page, SelectedActionsField, stringWriter.ToString());
	}

	private static IList<string> GetAllActionsForEntity(IEntity entity)
	{
		IList<string> list = new List<string>();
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
}
