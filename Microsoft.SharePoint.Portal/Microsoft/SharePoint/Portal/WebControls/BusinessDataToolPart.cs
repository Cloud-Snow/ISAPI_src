using System;
using System.Collections;
using System.Globalization;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

internal abstract class BusinessDataToolPart : ToolPart
{
	protected const string SHAREDSTYLE = "SharedStyle";

	protected const string LOCALSTYLE = "LocalStyle";

	protected const string VSPickedEntity = "ViewStateForPickedEntity";

	private const string EntityPickerId = "BdtpEntityPicker";

	private const string ItemPickerId = "BdtpItemPicker";

	private const string STYLERADIOBUTTONID = "BdtpStyleRadioButtons";

	private const string userSectionHeadStart = "<div class=\"UserSectionHead\">";

	private const string sectionEnd = "</div>";

	private const string constBr = "<br/>";

	private const string userSectionBodyStart = "<div class=\"UserSectionBody\">";

	private const string userControlGroupStart = "<div class=\"UserControlGroup\">";

	private const string dottedLineStart = "<div style='width:100%' class='UserDottedLine'>";

	protected IEntityWebPart associatedWebPart;

	protected Microsoft.SharePoint.WebControls.EntityPicker entityPicker;

	protected RadioButtonList styleRadioButtons;

	protected Table toolPaneTable;

	protected CheckBox displayToolBar;

	protected CheckBox displayAnimation;

	protected LiteralControl connectedLabel;

	protected Microsoft.SharePoint.WebControls.ItemPicker itemPicker;

	protected bool shouldRegenerateView;

	private string oldTitle;

	private IEntity oldEntity;

	private ILobSystemInstance oldSystemInstance;

	private bool toolpaneJustLoaded;

	protected virtual string TitleFormatString => null;

	protected bool ToolpaneJustLoaded => toolpaneJustLoaded;

	public BusinessDataToolPart()
	{
	}

	public override void ApplyChanges()
	{
		EnsureChildControls();
		ILobSystemInstance selectedLobSystemInstance = GetSelectedLobSystemInstance();
		IEntity selectedEntity = GetSelectedEntity();
		string lobSystemInstanceName = associatedWebPart.LobSystemInstanceName;
		string entityName = associatedWebPart.EntityName;
		string entityNamespace = associatedWebPart.EntityNamespace;
		long entityId = associatedWebPart.EntityId;
		string text = selectedLobSystemInstance?.Name;
		string text2 = selectedEntity?.Name;
		string text3 = selectedEntity?.Namespace;
		long num = selectedEntity?.Id ?? 0;
		if (!BdcUtility.AreStringsEquivalent(entityName, text2) || !BdcUtility.AreStringsEquivalent(lobSystemInstanceName, text) || !BdcUtility.AreStringsEquivalent(entityNamespace, text3) || entityId != num)
		{
			shouldRegenerateView = true;
			SetTitle(selectedEntity);
			associatedWebPart.EntityName = text2;
			associatedWebPart.EntityNamespace = text3;
			associatedWebPart.LobSystemInstanceName = text;
			associatedWebPart.EntityId = num;
			RemoveConnections();
		}
		if (displayToolBar != null)
		{
			associatedWebPart.ShouldDisplayToolBar = displayToolBar.Checked;
		}
		if (displayAnimation != null)
		{
			associatedWebPart.ShouldDisplayAnimation = displayAnimation.Checked;
		}
	}

	public override void SyncChanges()
	{
		base.SyncChanges();
		toolpaneJustLoaded = true;
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		toolpaneJustLoaded = !base.WebPartToEdit.UniqueID.Equals(ViewState["EditedWebpartID"]);
		ViewState["EditedWebpartID"] = base.WebPartToEdit.UniqueID;
		associatedWebPart = (IEntityWebPart)base.WebPartToEdit;
		oldTitle = base.ParentToolPane.SelectedWebPart.Title;
		if (!string.IsNullOrEmpty(associatedWebPart.LobSystemInstanceName) && !string.IsNullOrEmpty(associatedWebPart.EntityName) && !string.IsNullOrEmpty(associatedWebPart.EntityNamespace))
		{
			try
			{
				oldSystemInstance = associatedWebPart.LobSystemInstance;
				oldEntity = associatedWebPart.BdcEntity;
			}
			catch (MetadataObjectNotFoundException ex)
			{
				ULS.SendTraceTag(947206201u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex.ToString());
			}
		}
		string text = null;
		if (entityPicker != null && !entityPicker.PickedValue.IsEmpty)
		{
			text = entityPicker.PickedValue.First.Id + ":" + entityPicker.PickedValue.Second.Id;
		}
		if (text != (string)ViewState["ViewStateForPickedEntity"])
		{
			OnEntityChanged(null, null);
		}
	}

	protected override void LoadViewState(object savedState)
	{
		base.LoadViewState(savedState);
	}

	protected override object SaveViewState()
	{
		return base.SaveViewState();
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (!entityPicker.PickedValue.IsEmpty)
		{
			ViewState["ViewStateForPickedEntity"] = entityPicker.PickedValue.First.Id + ":" + entityPicker.PickedValue.Second.Id;
		}
		else
		{
			ViewState["ViewStateForPickedEntity"] = null;
		}
	}

	protected void AddItemPicker()
	{
		itemPicker = new Microsoft.SharePoint.WebControls.ItemPicker();
		itemPicker.ID = "BdtpItemPicker";
		itemPicker.MultiSelect = false;
		ConfigureItemPicker();
		connectedLabel = new LiteralControl(StringResourceManager.GetString(LocStringId.BusinessDataDetailsToolPart_PartIsConnected_Text));
		AddToolPaneControl(StringResourceManager.GetString(LocStringId.BusinessDataToolPart_Item_Text), null, false, connectedLabel, itemPicker);
	}

	protected bool IsConnected()
	{
		bool result = false;
		SPWebPartManager sPWebPartManager = (SPWebPartManager)WebPartManager.GetCurrentWebPartManager(Page);
		foreach (SPWebPartConnection sPWebPartConnection in sPWebPartManager.SPWebPartConnections)
		{
			if (sPWebPartConnection.Consumer.Equals(associatedWebPart))
			{
				result = true;
				break;
			}
		}
		return result;
	}

	protected void DisplayPickerOrConnectionMessage()
	{
		if (IsConnected())
		{
			connectedLabel.Visible = true;
			itemPicker.Visible = false;
		}
		else
		{
			itemPicker.Visible = true;
			connectedLabel.Visible = false;
			ConfigureItemPicker();
		}
	}

	protected void AddEntityPicker()
	{
		entityPicker = new Microsoft.SharePoint.WebControls.EntityPicker();
		entityPicker.ID = "BdtpEntityPicker";
		entityPicker.AutoPostBack = true;
		entityPicker.MultiSelect = false;
		entityPicker.ValidatorEnabled = true;
		AddEntityPickerValidators(entityPicker);
		if (oldSystemInstance != null && oldEntity != null)
		{
			Pair<ILobSystemInstance, IEntity> pickedValue = new Pair<ILobSystemInstance, IEntity>(oldSystemInstance, oldEntity);
			if (!pickedValue.IsNullOrEmpty)
			{
				entityPicker.PickedValue = pickedValue;
			}
		}
		AddToolPaneControl(StringResourceManager.GetString(LocStringId.BusinessDataToolPart_Type_Text), null, false, entityPicker);
	}

	protected void AddStyle()
	{
		Controls.Add(new LiteralControl(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.BusinessDataToolPart_Style_Text))));
		Controls.Add(new LiteralControl("<br>"));
		Controls.Add(new LiteralControl(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.BusinessDataToolPart_Style_Description_Text))));
		styleRadioButtons = new RadioButtonList();
		styleRadioButtons.ID = "BdtpStyleRadioButtons";
		styleRadioButtons.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.BusinessDataToolPart_SharedStyle_Text), "SharedStyle"));
		styleRadioButtons.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.BusinessDataToolPart_LocalStyle_Text), "LocalStyle"));
		if (string.IsNullOrEmpty(associatedWebPart.StyleSheet))
		{
			styleRadioButtons.SelectedIndex = 0;
		}
		else
		{
			styleRadioButtons.SelectedIndex = 1;
		}
		Controls.Add(styleRadioButtons);
		Controls.Add(new LiteralControl("<br>"));
		Controls.Add(new LiteralControl("<br>"));
	}

	protected override void CreateChildControls()
	{
		toolPaneTable = new Table();
		toolPaneTable.CellSpacing = 0;
		toolPaneTable.Attributes.Add("style", "border-width:0px;width:100%;border-collapse:collapse;");
		Controls.Add(toolPaneTable);
		AddEntityPicker();
		base.CreateChildControls();
	}

	protected void AddDisplayToolBarOption()
	{
		displayToolBar = new CheckBox();
		displayToolBar.Checked = associatedWebPart.ShouldDisplayToolBar;
		displayToolBar.Text = SPHttpUtility.NoEncode(StringResourceManager.GetString(LocStringId.BusinessDataToolPart_Display_Toolbar));
		AddToolPaneControl(null, null, true, displayToolBar);
	}

	protected void AddDisplayAnimationOption()
	{
		displayAnimation = new CheckBox();
		displayAnimation.Checked = associatedWebPart.ShouldDisplayAnimation;
		displayAnimation.Text = SPHttpUtility.NoEncode(StringResourceManager.GetString(LocStringId.BusinessDataToolPart_Display_Animation));
		AddToolPaneControl(null, null, true, displayAnimation);
	}

	protected void AddToolPaneControl(string label, string description, bool useLineBreaks, params Control[] newControls)
	{
		TableRow tableRow = new TableRow();
		TableCell tableCell = new TableCell();
		if (label != null)
		{
			tableCell.Controls.Add(new LiteralControl("<div class=\"UserSectionHead\">"));
			Label label2 = new Label();
			label2.Text = SPHttpUtility.HtmlEncode(label);
			tableCell.Controls.Add(label2);
			tableCell.Controls.Add(new LiteralControl("</div>"));
		}
		tableCell.Controls.Add(new LiteralControl("<div class=\"UserSectionBody\"><div class=\"UserControlGroup\">"));
		if (description != null)
		{
			tableCell.Controls.Add(new LiteralControl(description + "<br/><br/>"));
		}
		checked
		{
			for (int i = 0; i < newControls.Length; i++)
			{
				tableCell.Controls.Add(newControls[i]);
				if (useLineBreaks && i != newControls.Length - 1)
				{
					tableCell.Controls.Add(new LiteralControl("<br/><br/>"));
				}
			}
			tableCell.Controls.Add(new LiteralControl("</div></div>"));
			tableCell.Controls.Add(new LiteralControl("<div style='width:100%' class='UserDottedLine'></div>"));
			tableRow.Cells.Add(tableCell);
			toolPaneTable.Rows.Add(tableRow);
		}
	}

	protected ILobSystemInstance GetSelectedLobSystemInstance()
	{
		ILobSystemInstance result = null;
		Pair<ILobSystemInstance, IEntity> pickedValue = entityPicker.PickedValue;
		if (!pickedValue.IsNullOrEmpty)
		{
			result = pickedValue.First;
		}
		return result;
	}

	protected IEntity GetSelectedEntity()
	{
		IEntity result = null;
		Pair<ILobSystemInstance, IEntity> pickedValue = entityPicker.PickedValue;
		if (!pickedValue.IsNullOrEmpty)
		{
			result = pickedValue.Second;
		}
		return result;
	}

	protected IEntity GetEntity()
	{
		return GetSelectedEntity();
	}

	protected virtual IFieldCollection GetViewFields()
	{
		IFieldCollection result = null;
		IEntity entity = GetEntity();
		if (entity != null)
		{
			result = entity.GetDefaultSpecificFinderView().Fields;
		}
		return result;
	}

	protected void AddDataSourceMarkup()
	{
		BusinessDataWebPart businessDataWebPart = (BusinessDataWebPart)associatedWebPart;
		Microsoft.SharePoint.WebControls.BdcDataSource bdcDataSource = new Microsoft.SharePoint.WebControls.BdcDataSource();
		SetDataSourceMarkupProperties(bdcDataSource);
		businessDataWebPart.DataSourcesString = string.Empty;
		businessDataWebPart.DataSources.Clear();
		businessDataWebPart.DataSources.Add(bdcDataSource);
	}

	protected virtual void SetDataSourceMarkupProperties(Microsoft.SharePoint.WebControls.BdcDataSource bdcDataSource)
	{
		BusinessDataWebPart businessDataWebPart = (BusinessDataWebPart)associatedWebPart;
		bdcDataSource.LobSystemInstanceName = businessDataWebPart.LobSystemInstanceName;
		bdcDataSource.EntityName = businessDataWebPart.EntityName;
		bdcDataSource.EntityNamespace = businessDataWebPart.EntityNamespace;
	}

	protected void RemoveConnections()
	{
		SPWebPartManager sPWebPartManager = (SPWebPartManager)WebPartManager.GetCurrentWebPartManager(Page);
		foreach (SPWebPartConnection sPWebPartConnection in sPWebPartManager.SPWebPartConnections)
		{
			if (sPWebPartConnection.Provider != null && sPWebPartConnection.Provider.Equals(associatedWebPart))
			{
				sPWebPartManager.SPDisconnectWebParts(sPWebPartConnection);
			}
			if (sPWebPartConnection.Consumer != null && sPWebPartConnection.Consumer.Equals(associatedWebPart))
			{
				sPWebPartManager.SPDisconnectWebParts(sPWebPartConnection);
			}
		}
	}

	protected void ConfigureItemPicker()
	{
		ILobSystemInstance selectedLobSystemInstance = GetSelectedLobSystemInstance();
		if (itemPicker == null)
		{
			return;
		}
		itemPicker.Enabled = selectedLobSystemInstance != null;
		if (selectedLobSystemInstance == null)
		{
			return;
		}
		IEntity entity = GetEntity();
		itemPicker.Enabled = entity != null;
		if (entity == null)
		{
			return;
		}
		IFieldCollection fields = entity.GetDefaultSpecificFinderView().Fields;
		string text = null;
		string text2 = null;
		string[] array = new string[fields.Count];
		string text3 = null;
		INamedPropertyDictionary properties = entity.GetProperties();
		if (properties.ContainsKey("Title"))
		{
			text3 = (string)properties["Title"];
		}
		for (int i = 0; i < fields.Count; i = checked(i + 1))
		{
			if (fields[i].TypeDescriptor.ContainsIdentifier)
			{
				text = fields[i].Name;
			}
			if (fields[i].Name == text3)
			{
				text2 = fields[i].Name;
			}
			array[i] = fields[i].Name;
		}
		Microsoft.SharePoint.WebControls.ItemPickerExtendedData itemPickerExtendedData = new Microsoft.SharePoint.WebControls.ItemPickerExtendedData();
		itemPickerExtendedData.PrimaryColumnName = ((!string.IsNullOrEmpty(text2)) ? text2 : text);
		itemPickerExtendedData.SystemInstanceName = selectedLobSystemInstance.Name;
		itemPickerExtendedData.EntityName = entity.Name;
		itemPickerExtendedData.EntityNamespace = entity.Namespace;
		itemPickerExtendedData.FillDefaultSecondaryColumns = true;
		itemPicker.ExtendedData = itemPickerExtendedData;
		string itemId = GetItemId();
		IEntity bdcEntity = associatedWebPart.BdcEntity;
		ULS.SendTraceTag(925989497u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "BusinessDataToolPart::ConfigureItemPicker Selected entity count = " + itemPicker.Entities.Count);
		itemPicker.Validate();
		if (!ToolpaneJustLoaded || itemPicker.Entities.Count != 0)
		{
			return;
		}
		if (!string.IsNullOrEmpty(itemId) && bdcEntity != null && entity.Name == bdcEntity.Name && entity.Namespace == bdcEntity.Namespace)
		{
			IEntityInstance entityInstance = null;
			try
			{
				entityInstance = BdcUtility.FindEntity(entity, entity.GetDefaultSpecificFinderView().Name, Microsoft.SharePoint.BusinessData.Infrastructure.EntityInstanceIdEncoder.DecodeEntityInstanceId(itemId), associatedWebPart.LobSystemInstance);
			}
			catch (Exception ex)
			{
				LogException(ex, "ConfigureItemPicker");
			}
			if (entityInstance == null)
			{
				return;
			}
			PickerEntity pickerEntity = new PickerEntity();
			pickerEntity.Key = itemId;
			if (text3 != null)
			{
				object obj = null;
				try
				{
					obj = entityInstance[text3];
				}
				catch
				{
				}
				if (obj != null)
				{
					pickerEntity.DisplayText = obj.ToString();
				}
				else
				{
					pickerEntity.DisplayText = itemId;
				}
			}
			else
			{
				pickerEntity.DisplayText = itemId;
			}
			bool flag = true;
			try
			{
				string[] array2 = array;
				foreach (string text4 in array2)
				{
					pickerEntity.EntityData[text4] = entityInstance[text4];
				}
			}
			catch (Exception ex2)
			{
				flag = false;
				LogException(ex2, "ConfigureItemPicker");
			}
			if (flag)
			{
				pickerEntity.IsResolved = true;
				ArrayList arrayList = new ArrayList();
				arrayList.Add(pickerEntity);
				itemPicker.UpdateEntities(arrayList);
			}
		}
		else
		{
			itemPicker.UpdateEntities(new ArrayList());
		}
	}

	protected bool DoesEntityHaveStreamableFields()
	{
		bool result = false;
		IEntity entity = GetEntity();
		if (entity != null)
		{
			result = entity.GetMethodInstances(MethodInstanceType.StreamAccessor).Count > 0;
		}
		return result;
	}

	protected virtual string GetItemId()
	{
		return null;
	}

	protected static void LogException(Exception ex, string methodName)
	{
		ULS.SendTraceTag(929593713u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception in BusinessDataActionsToolPart::" + methodName + ":" + ex.ToString());
	}

	protected virtual void AddEntityPickerValidators(Microsoft.SharePoint.WebControls.EntityPicker entityPicker)
	{
		entityPicker.AddBdcAccessorMatchValidator(BdcUtility.BdcAccessorMatchValidators.ValidateEntitySecurity);
	}

	protected virtual void OnEntityChanged(object sender, EventArgs e)
	{
	}

	protected void AddPickerOnClick(Button button, string hiddenFieldName, string mode, string optionalParameters)
	{
		if (button != null)
		{
			button.Attributes["onclick"] = GetShowPickerScript(hiddenFieldName, mode, optionalParameters);
		}
		SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), hiddenFieldName, GetPickerCallBackScript(hiddenFieldName));
	}

	private void SetTitle(IEntity newEntity)
	{
		if (newEntity != null)
		{
			Microsoft.SharePoint.WebPartPages.WebPart selectedWebPart = base.ParentToolPane.SelectedWebPart;
			string title = selectedWebPart.Title;
			if (title == oldTitle && (oldEntity == null || oldTitle == CreateAutoTitle(oldEntity)))
			{
				selectedWebPart.Title = CreateAutoTitle(newEntity);
			}
		}
	}

	private string CreateAutoTitle(IEntity entity)
	{
		string result = null;
		if (entity != null)
		{
			string localizedName = BdcUtility.GetLocalizedName(entity);
			string titleFormatString = TitleFormatString;
			result = ((!string.IsNullOrEmpty(titleFormatString)) ? string.Format(CultureInfo.CurrentCulture, titleFormatString, new object[1] { localizedName }) : localizedName);
		}
		return result;
	}

	private string GetShowPickerScript(string hiddenFieldName, string mode, string optionalParameters)
	{
		IEntity entity = GetEntity();
		if (entity == null)
		{
			return null;
		}
		string text = SPHttpUtility.EcmaScriptStringLiteralEncode(string.Format(CultureInfo.CurrentCulture, "{0}?Mode={1}&EntityNamespace={2}&EntityName={3}{4}", ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWeb, "GenericPicker.aspx"), mode, SPHttpUtility.UrlPathEncode(entity.Namespace, allowHashParameter: false, encodeUnicodeCharacters: true), SPHttpUtility.UrlPathEncode(entity.Name, allowHashParameter: false, encodeUnicodeCharacters: true), string.IsNullOrEmpty(optionalParameters) ? "" : optionalParameters));
		return string.Format(CultureInfo.CurrentCulture, "javascript: commonShowModalDialog('{0}', '', Set{1}, {1}); return false", new object[2] { text, hiddenFieldName });
	}

	private static string GetPickerCallBackScript(string hiddenFieldName)
	{
		return string.Format(CultureInfo.CurrentCulture, "\r\n                function Set{0}(retVal)\r\n                {{\r\n                    if(retVal && retVal!=\"undefined\")\r\n                        document.getElementById('{0}').value = retVal;\r\n                }}\r\n                ", new object[1] { hiddenFieldName });
	}
}
