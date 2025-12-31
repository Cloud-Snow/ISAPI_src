using System;
using System.Collections;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class BusinessDataFieldEditor : UserControl, IFieldEditor
{
	internal const string c_strSecondaryFieldsSelectionState = "SecondaryFieldsSelectionState";

	internal const string c_strSelectedEntity = "SelectedEntity";

	private Guid c_PremiumSpsFeatureId = new Guid("0806D127-06E6-447A-980E-2E90B03101B8");

	protected Label ErrorLabel;

	protected Label EntityTypeLabel;

	protected EntityPicker EntityPicker;

	protected DropDownList PrimaryFieldList;

	protected InputFormControl SecondaryFieldsSection;

	protected CheckBox ActionMenuCheck;

	protected CheckBox ProfileCheck;

	protected CheckBoxList SecondaryFieldsList;

	public bool DisplayAsNewSection => false;

	public void InitializeWithField(SPField field)
	{
		if (field != null && !(field is SPBusinessDataField))
		{
			throw new ArgumentException(SPResource.GetString("Exception_BusinessDataFieldEditor_ascx_cs0"));
		}
		SPBusinessDataField sPBusinessDataField = null;
		try
		{
			if (!Page.IsPostBack)
			{
				sPBusinessDataField = (SPBusinessDataField)field;
				if (sPBusinessDataField != null)
				{
					ActionMenuCheck.Checked = sPBusinessDataField.HasActions;
					ProfileCheck.Checked = !string.IsNullOrEmpty(sPBusinessDataField.Profile);
					EntityPicker.Enabled = false;
				}
				else
				{
					ActionMenuCheck.Checked = true;
					ProfileCheck.Checked = true;
				}
				try
				{
					PopulateEntityBox(sPBusinessDataField);
					PopulateFieldLists(sPBusinessDataField);
					return;
				}
				catch (Exception ex)
				{
					EntityPicker.Enabled = false;
					ErrorLabel.Text = BdcClientUtil.ConstructErrorMessage(ex, string.Empty, string.Empty, execution: true, null, sendWatsonIfNeeded: true);
					return;
				}
			}
			if (field == null)
			{
				EntityPicker.AddBdcAccessorMatchValidator(BdcAccessor.BdcAccessorMatchValidators.ValidateEntitySecurity);
				EntityPicker.AddBdcAccessorMatchValidator(BdcAccessor.BdcAccessorMatchValidators.ValidateFindSpecificExistence);
				string text = null;
				if (EntityPicker != null && !EntityPicker.PickedValue.IsEmpty)
				{
					text = BdcClientUtil.CombineStrings(new string[3]
					{
						EntityPicker.PickedValue.First.Name,
						EntityPicker.PickedValue.Second.Name,
						EntityPicker.PickedValue.Second.Namespace
					});
				}
				if (text != (string)ViewState["SelectedEntity"])
				{
					EntityTypeChanged(null, null);
				}
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(892498275u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.High, "Exception thrown while initializing the BusinessDataFieldEditor " + ex2.ToString());
			string systemName = ((sPBusinessDataField != null) ? sPBusinessDataField.SystemInstanceName : string.Empty);
			string entityName = ((sPBusinessDataField != null) ? sPBusinessDataField.EntityName : string.Empty);
			string entityNamespace = ((sPBusinessDataField != null) ? sPBusinessDataField.EntityNamespace : string.Empty);
			string localizedName = BdcClientUtil.GetLocalizedName(BdcClientUtil.GetEntity(BdcClientUtil.MetadataCatalog, entityNamespace, entityName));
			ErrorLabel.Text = BdcClientUtil.ConstructErrorMessage(ex2, systemName, localizedName, execution: false);
			DisableControls();
		}
	}

	public void OnSaveChange(SPField field, bool bNewField)
	{
		if (!(field is SPBusinessDataField))
		{
			throw new ArgumentException(SPResource.GetString("Exception_BusinessDataFieldEditor_ascx_cs0"));
		}
		if (EntityPicker.PickedValue.IsEmpty)
		{
			return;
		}
		SPBusinessDataField sPBusinessDataField = (SPBusinessDataField)field;
		if (sPBusinessDataField == null)
		{
			throw new ArgumentNullException("field");
		}
		ILobSystemInstance first = EntityPicker.PickedValue.First;
		IEntity second = EntityPicker.PickedValue.Second;
		string name = second.Name;
		string entityNamespace = second.Namespace;
		string lobSystemInstanceName = (sPBusinessDataField.SystemInstanceName = first.Name);
		sPBusinessDataField.EntityName = name;
		sPBusinessDataField.EntityNamespace = entityNamespace;
		sPBusinessDataField.BdcFieldName = PrimaryFieldList.SelectedItem.Value;
		if (ProfileCheck.Checked)
		{
			sPBusinessDataField.Profile = BdcClientUtil.BuildActionRedirectorUrl(entityNamespace, name, lobSystemInstanceName, null, null, prepareForItemId: true);
		}
		else
		{
			sPBusinessDataField.Profile = string.Empty;
		}
		sPBusinessDataField.HasActions = ActionMenuCheck.Checked;
		ArrayList arrayList = new ArrayList();
		for (int i = 0; i < SecondaryFieldsList.Items.Count; i++)
		{
			if (SecondaryFieldsList.Items[i].Selected)
			{
				arrayList.Add(SecondaryFieldsList.Items[i].Value);
			}
		}
		sPBusinessDataField.SetSecondaryFieldsNames((string[])arrayList.ToArray(typeof(string)));
	}

	protected override void OnLoad(EventArgs e)
	{
		EntityPicker.MultiSelect = false;
		EntityPicker.AutoPostBack = true;
		if (ViewState["SelectedEntity"] != null)
		{
			string[] array = BdcClientUtil.SplitStrings((string)ViewState["SelectedEntity"]);
			string lobSystemInstanceName = array[0];
			string entityName = array[1];
			string entityNamespace = array[2];
			try
			{
				Pair<ILobSystemInstance, IEntity> pickedValue = new Pair<ILobSystemInstance, IEntity>(BdcClientUtil.GetLobSystemInstance(BdcClientUtil.MetadataCatalog, entityNamespace, entityName, lobSystemInstanceName), BdcClientUtil.GetEntity(BdcClientUtil.MetadataCatalog, entityNamespace, entityName));
				EntityPicker.PickedValue = pickedValue;
			}
			catch (MetadataObjectNotFoundException)
			{
				ViewState["SelectedEntity"] = null;
			}
		}
		ActionMenuCheck.Text = SPResource.GetString("BusinessDataFieldEditor_HasActions_Text");
		ProfileCheck.Text = SPResource.GetString("BusinessDataFieldEditor_LinkToProfile_Text");
		base.OnLoad(e);
	}

	private void DisableControls()
	{
		EntityPicker.Enabled = false;
		PrimaryFieldList.Enabled = false;
		ActionMenuCheck.Enabled = false;
		ProfileCheck.Enabled = false;
		SecondaryFieldsList.Enabled = false;
	}

	private void SaveFieldsSelection()
	{
		string text = (string)ViewState["SelectedEntity"];
		if (SecondaryFieldsList.Items.Count > 0 && !string.IsNullOrEmpty(text))
		{
			ArrayList arrayList = new ArrayList();
			for (int i = 0; i < SecondaryFieldsList.Items.Count; i++)
			{
				if (SecondaryFieldsList.Items[i].Selected)
				{
					arrayList.Add(SecondaryFieldsList.Items[i].Value);
				}
			}
			ViewState["SecondaryFieldsSelectionState" + text] = arrayList;
		}
		if (!EntityPicker.PickedValue.IsEmpty)
		{
			ILobSystemInstance first = EntityPicker.PickedValue.First;
			IEntity second = EntityPicker.PickedValue.Second;
			ViewState["SelectedEntity"] = BdcClientUtil.CombineStrings(new string[3] { first.Name, second.Name, second.Namespace });
		}
		else
		{
			ViewState["SelectedEntity"] = null;
		}
	}

	private string[] LoadFieldsSelection(SPBusinessDataField bizDataField)
	{
		string[] result = new string[0];
		string key = "SecondaryFieldsSelectionState" + BdcClientUtil.CombineStrings(new string[2]
		{
			EntityPicker.PickedValue.Second.Name,
			EntityPicker.PickedValue.First.Name
		});
		if (ViewState[key] != null)
		{
			ArrayList arrayList = (ArrayList)ViewState[key];
			result = (string[])arrayList.ToArray(typeof(string));
		}
		if (bizDataField != null && !Page.IsPostBack)
		{
			result = bizDataField.GetSecondaryFieldsNames();
		}
		return result;
	}

	private void PopulateFieldLists(SPBusinessDataField bizDataField)
	{
		EnsureChildControls();
		SaveFieldsSelection();
		PrimaryFieldList.Items.Clear();
		SecondaryFieldsList.Items.Clear();
		if (EntityPicker.PickedValue.IsEmpty)
		{
			PrimaryFieldList.Enabled = false;
			ActionMenuCheck.Enabled = false;
			ProfileCheck.Enabled = false;
			SecondaryFieldsSection.Visible = false;
			return;
		}
		PrimaryFieldList.Enabled = true;
		ActionMenuCheck.Enabled = true;
		ProfileCheck.Enabled = true;
		SecondaryFieldsSection.Visible = true;
		EntityPicker.PickedValue.First.GetLobSystem();
		IEntity second = EntityPicker.PickedValue.Second;
		IView defaultSpecificFinderView = second.GetDefaultSpecificFinderView();
		string text = null;
		INamedPropertyDictionary properties = second.GetProperties();
		if (properties.ContainsKey("Title"))
		{
			text = (string)properties["Title"];
		}
		string text2 = null;
		if (bizDataField != null)
		{
			text2 = bizDataField.BdcFieldName;
		}
		string[] array = LoadFieldsSelection(bizDataField);
		SortedList sortedList = new SortedList();
		foreach (IField field in defaultSpecificFinderView.Fields)
		{
			ITypeDescriptor typeDescriptor = field.TypeDescriptor;
			Type dotNetType = typeDescriptor.GetParameter().TypeReflector.GetDotNetType(typeDescriptor);
			if (!dotNetType.IsArray)
			{
				sortedList.Add(BdcClientUtil.GetLocalizedName(field), field.Name);
			}
		}
		foreach (DictionaryEntry item in sortedList)
		{
			string text3 = (string)item.Value;
			string text4 = (string)item.Key;
			PrimaryFieldList.Items.Add(new ListItem(text4, text3));
			if (text3 == text2)
			{
				PrimaryFieldList.SelectedIndex = PrimaryFieldList.Items.Count - 1;
			}
			if (bizDataField == null && text == text3)
			{
				PrimaryFieldList.SelectedIndex = PrimaryFieldList.Items.Count - 1;
			}
			ListItem listItem = new ListItem(SPHttpUtility.HtmlEncode(text4), text3);
			listItem.Selected = false;
			listItem.Attributes.Add("onclick", "UpdateSelectAllCheckBox('" + SPHttpUtility.NoEncode(SecondaryFieldsList.ClientID) + "');");
			string[] array2 = array;
			foreach (string text5 in array2)
			{
				if (text5 == text3)
				{
					listItem.Selected = true;
					break;
				}
			}
			SecondaryFieldsList.Items.Add(listItem);
		}
	}

	private void PopulateEntityBox(SPBusinessDataField bizDataField)
	{
		string text = null;
		string text2 = null;
		string text3 = null;
		if (bizDataField == null)
		{
			return;
		}
		text = bizDataField.SystemInstanceName;
		text2 = bizDataField.EntityNamespace;
		text3 = bizDataField.EntityName;
		try
		{
			ILobSystemInstance lobSystemInstance = BdcClientUtil.GetLobSystemInstance(BdcClientUtil.MetadataCatalog, text2, text3, text);
			IEntity entity = BdcClientUtil.MetadataCatalog.GetEntity(text2, text3);
			if (entity != null && lobSystemInstance != null)
			{
				Pair<ILobSystemInstance, IEntity> pickedValue = new Pair<ILobSystemInstance, IEntity>(lobSystemInstance, entity);
				EntityPicker.PickedValue = pickedValue;
			}
		}
		catch (MetadataObjectNotFoundException)
		{
		}
	}

	protected void EntityTypeChanged(object sender, EventArgs e)
	{
		try
		{
			PopulateFieldLists(null);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(892498481u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.High, "Exception thrown while switching entities in BusinessDataFieldEditor " + ex.ToString());
			ErrorLabel.Text = SPHttpUtility.NoEncode(BdcClientUtil.ConstructErrorMessage(ex, string.Empty, string.Empty, execution: false));
			DisableControls();
		}
		Page.SetFocus(PrimaryFieldList);
	}

	public BusinessDataFieldEditor()
	{
	}
}
