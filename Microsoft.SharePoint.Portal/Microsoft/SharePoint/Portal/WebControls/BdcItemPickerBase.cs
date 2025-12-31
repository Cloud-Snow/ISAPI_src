using System;
using System.Collections;
using System.Web.UI.WebControls.WebParts;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

internal abstract class BdcItemPickerBase<WPType> : ComposedPropertyEditor<WPType> where WPType : WebPart
{
	private Microsoft.SharePoint.WebControls.ItemPicker itemPicker;

	private BdcEntityEditorBase<WPType> entityEditor;

	public string SelectedKey
	{
		get
		{
			if (base.Host == null)
			{
				throw new InvalidOperationException();
			}
			ConfigureItemPicker();
			itemPicker.Validate();
			foreach (object entity in itemPicker.Entities)
			{
				if (entity is PickerEntity { IsResolved: not false } pickerEntity)
				{
					return pickerEntity.Key;
				}
			}
			return null;
		}
	}

	public BdcItemPickerBase(BdcEntityEditorBase<WPType> entityEditor)
	{
		this.entityEditor = entityEditor;
		EventHandler value = delegate
		{
			ConfigureItemPicker();
		};
		entityEditor.EntityChanged += value;
	}

	protected override void CreateChildControls()
	{
		itemPicker = new Microsoft.SharePoint.WebControls.ItemPicker();
		itemPicker.ID = "ItemPicker";
		base.Host.Controls.Add(itemPicker);
	}

	protected void SyncChanges(string encodedId)
	{
		ConfigureItemPicker();
		IEntity selectedEntity = entityEditor.SelectedEntity;
		IEntityInstance entityInstance = null;
		if (selectedEntity != null && !string.IsNullOrEmpty(encodedId) && EntityInstanceIdEncoder.IsEncodedIdentifier(encodedId))
		{
			try
			{
				object[] userValues = EntityInstanceIdEncoder.DecodeEntityInstanceId(encodedId);
				entityInstance = BdcUtility.FindEntity(selectedEntity, BdcUtility.GetDefaultMethod(selectedEntity, MethodInstanceType.SpecificFinder).Name, userValues, entityEditor.SelectedSystemInstance);
			}
			catch
			{
			}
		}
		if (entityInstance == null)
		{
			if (itemPicker != null)
			{
				itemPicker.UpdateEntities(new ArrayList());
			}
			return;
		}
		string titleField = GetTitleField(selectedEntity);
		string text = null;
		if (titleField != null)
		{
			try
			{
				object formatted = entityInstance.GetFormatted(titleField);
				if (formatted != null)
				{
					text = formatted.ToString();
				}
			}
			catch
			{
			}
		}
		if (string.IsNullOrEmpty(text))
		{
			text = encodedId;
		}
		PickerEntity pickerEntity = new PickerEntity();
		pickerEntity.Key = encodedId;
		pickerEntity.DisplayText = text;
		pickerEntity.IsResolved = true;
		ArrayList arrayList = new ArrayList();
		arrayList.Add(pickerEntity);
		itemPicker.UpdateEntities(arrayList);
	}

	private void ConfigureItemPicker()
	{
		base.Host.EnsureChildControls();
		Microsoft.SharePoint.WebControls.ItemPickerExtendedData itemPickerExtendedData = new Microsoft.SharePoint.WebControls.ItemPickerExtendedData();
		IEntity selectedEntity = entityEditor.SelectedEntity;
		if (selectedEntity == null || selectedEntity.GetMethodInstances(MethodInstanceType.SpecificFinder).Count <= 0)
		{
			itemPicker.Enabled = false;
		}
		else
		{
			string titleField = GetTitleField(selectedEntity);
			itemPicker.Enabled = true;
			itemPickerExtendedData.EntityName = selectedEntity.Name;
			itemPickerExtendedData.SystemInstanceName = entityEditor.SelectedSystemInstance.Name;
			itemPickerExtendedData.EntityNamespace = entityEditor.SelectedEntity.Namespace;
			itemPickerExtendedData.PrimaryColumnName = titleField;
		}
		itemPickerExtendedData.SetSecondaryColumnNames(new string[0]);
		itemPicker.MultiSelect = false;
		itemPicker.AutoPostBack = false;
		itemPicker.ExtendedData = itemPickerExtendedData;
	}

	private static string GetTitleField(IEntity entity)
	{
		entity.GetProperties().TryGetValue("Title", out var value);
		return value as string;
	}
}
