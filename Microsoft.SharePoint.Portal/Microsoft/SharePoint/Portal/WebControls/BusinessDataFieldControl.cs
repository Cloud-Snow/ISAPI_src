using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class BusinessDataFieldControl : BaseFieldControl
{
	private List<string> SecondaryFieldWssNames;

	private List<string> SecondaryFieldBdcNames;

	protected ItemPicker picker;

	public override object Value
	{
		get
		{
			EnsureChildControls();
			if (picker.Entities.Count == 0)
			{
				return null;
			}
			PickerEntity pickerEntity = (PickerEntity)picker.Entities[0];
			BusinessDataField businessDataField = (BusinessDataField)Field;
			foreach (Field bdcField in businessDataField.BdcFields)
			{
				if (businessDataField.BdcFieldName == bdcField.Name)
				{
					return pickerEntity.EntityData[bdcField.TypeDescriptor.Id.ToString(CultureInfo.InvariantCulture)];
				}
			}
			return null;
		}
		set
		{
			EnsureChildControls();
			InitSecondaryFields();
			PickerEntity pickerEntity = new PickerEntity();
			if (base.Item[Field.RelatedField] != null)
			{
				pickerEntity.Key = base.Item[Field.RelatedField].ToString();
			}
			if (value != null)
			{
				pickerEntity.DisplayText = value.ToString();
			}
			else
			{
				pickerEntity.DisplayText = StringResourceManager.GetString(LocStringId.BusinessDataItemPicker_Blank_Text);
			}
			BusinessDataField businessDataField = (BusinessDataField)Field;
			foreach (Field bdcField in businessDataField.BdcFields)
			{
				string key = bdcField.TypeDescriptor.Id.ToString(CultureInfo.InvariantCulture);
				if (businessDataField.BdcFieldName == bdcField.Name)
				{
					pickerEntity.EntityData[key] = value;
				}
				for (int i = 0; i < SecondaryFieldWssNames.Count; i = checked(i + 1))
				{
					string text = HttpUtility.UrlDecode(SecondaryFieldBdcNames[i]);
					if (text == bdcField.Name)
					{
						pickerEntity.EntityData[key] = base.Item[SecondaryFieldWssNames[i]];
					}
				}
			}
			pickerEntity.IsResolved = true;
			ArrayList arrayList = new ArrayList();
			arrayList.Add(pickerEntity);
			picker.UpdateEntities(arrayList);
		}
	}

	protected override void CreateChildControls()
	{
		if (base.ControlMode == SPControlMode.Edit || base.ControlMode == SPControlMode.New)
		{
			picker = new ItemPicker();
			picker.ID = MakeDependentControlId("Picker");
			picker.TabIndex = 1;
			picker.MultiSelect = false;
			try
			{
				SetExtendedDataOnPicker(picker);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(947206003u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex.ToString());
				picker.ErrorMessage = BdcClientUtil.ConstructErrorMessage(ex, string.Empty, string.Empty, execution: true);
				picker.Enabled = false;
			}
			Controls.Add(picker);
			Controls.Add(new LiteralControl("<br>"));
		}
	}

	public override void Validate()
	{
		if (base.ControlMode == SPControlMode.Display || !base.IsValid)
		{
			return;
		}
		base.Validate();
		if (base.IsValid)
		{
			picker.Validate();
			if (Field.Required && picker.Entities.Count == 0)
			{
				base.IsValid = false;
				picker.ErrorMessage = StringResourceManager.GetString(LocStringId.BusinessDataFieldControl_EnterValue);
				base.ErrorMessage = " ";
			}
			if (!picker.IsValid)
			{
				base.IsValid = false;
				picker.ErrorMessage = StringResourceManager.GetString(LocStringId.BusinessDataFieldControl_EnterValidValue);
				base.ErrorMessage = " ";
			}
		}
	}

	private void InitSecondaryFields()
	{
		if (SecondaryFieldBdcNames == null)
		{
			SecondaryFieldBdcNames = MultiValPropertyToStrings("SecondaryFieldBdcNames");
			SecondaryFieldWssNames = MultiValPropertyToStrings("SecondaryFieldWssNames");
		}
	}

	private List<string> MultiValPropertyToStrings(string propName)
	{
		List<string> list = new List<string>();
		string property = Field.GetProperty(propName);
		if (!string.IsNullOrEmpty(property))
		{
			list.AddRange(property.Split(':'));
		}
		return list;
	}

	public override void UpdateFieldValueInItem()
	{
		EnsureChildControls();
		if (!picker.Enabled)
		{
			return;
		}
		picker.Validate();
		BusinessDataField businessDataField = (BusinessDataField)Field;
		if (picker.Entities.Count == 0)
		{
			EraseFieldValues(businessDataField);
			return;
		}
		PickerEntity pickerEntity = (PickerEntity)picker.Entities[0];
		if (!pickerEntity.IsResolved)
		{
			EraseFieldValues(businessDataField);
			return;
		}
		ItemFieldValue = Value;
		InitSecondaryFields();
		if (pickerEntity.EntityData == null)
		{
			return;
		}
		for (int i = 0; i < SecondaryFieldWssNames.Count; i = checked(i + 1))
		{
			string fieldName = SecondaryFieldWssNames[i];
			string text = HttpUtility.UrlDecode(SecondaryFieldBdcNames[i]);
			foreach (Field bdcField in businessDataField.BdcFields)
			{
				if (text == bdcField.Name)
				{
					base.Item[fieldName] = pickerEntity.EntityData[bdcField.TypeDescriptor.Id.ToString(CultureInfo.InvariantCulture)];
				}
			}
		}
		base.Item[Field.RelatedField] = pickerEntity.Key;
	}

	private void EraseFieldValues(BusinessDataField bizDataField)
	{
		ItemFieldValue = null;
		base.Item[Field.RelatedField] = null;
		for (int i = 0; i < SecondaryFieldWssNames.Count; i = checked(i + 1))
		{
			base.Item[SecondaryFieldWssNames[i]] = null;
		}
	}

	public string MakeDependentControlId(string s)
	{
		return Field.Id.ToString().Replace('-', '_') + "_" + s;
	}

	private void SetExtendedDataOnPicker(ItemPicker picker)
	{
		BusinessDataField businessDataField = (BusinessDataField)Field;
		ItemPickerExtendedData itemPickerExtendedData = new ItemPickerExtendedData();
		LobSystemInstance lobSystemInstanceByName = ApplicationRegistry.GetLobSystemInstanceByName(businessDataField.SystemInstanceName);
		itemPickerExtendedData.SystemInstanceId = lobSystemInstanceByName.Id;
		Entity entity = lobSystemInstanceByName.GetEntities()[businessDataField.EntityName];
		itemPickerExtendedData.EntityId = entity.Id;
		string[] secondaryFieldsNames = businessDataField.GetSecondaryFieldsNames();
		List<uint> list = new List<uint>();
		foreach (Field bdcField in businessDataField.BdcFields)
		{
			if (bdcField.Name == businessDataField.BdcFieldName)
			{
				itemPickerExtendedData.PrimaryColumnId = bdcField.TypeDescriptor.Id;
			}
			string[] array = secondaryFieldsNames;
			foreach (string text in array)
			{
				if (text == bdcField.Name)
				{
					list.Add(bdcField.TypeDescriptor.Id);
				}
			}
		}
		itemPickerExtendedData.SecondaryColumnsIds = list.ToArray();
		InitSecondaryFields();
		picker.ExtendedData = itemPickerExtendedData;
	}
}
