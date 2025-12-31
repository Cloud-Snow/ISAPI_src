using System;
using System.Text;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

internal abstract class BdcEntityEditorBase<WPType> : ComposedPropertyEditor<WPType> where WPType : WebPart
{
	private Microsoft.SharePoint.WebControls.EntityPicker entityPicker;

	private IEntity selectedEntity;

	private ILobSystemInstance selectedSystemInstance;

	private CustomValidator entityRequiredValidator;

	private IMetadataCatalog metadataCatalog;

	public IEntity SelectedEntity
	{
		get
		{
			EnsureSelectedEntity();
			return selectedEntity;
		}
	}

	public ILobSystemInstance SelectedSystemInstance
	{
		get
		{
			EnsureSelectedEntity();
			return selectedSystemInstance;
		}
	}

	private IMetadataCatalog MetadataCatalog
	{
		get
		{
			if (metadataCatalog == null)
			{
				metadataCatalog = BdcUtility.GetMetadataCatalog();
			}
			return metadataCatalog;
		}
	}

	public event EventHandler EntityChanged;

	private void OnEntityChanged()
	{
		selectedEntity = null;
		selectedSystemInstance = null;
		if (this.EntityChanged != null)
		{
			this.EntityChanged(this, null);
		}
	}

	protected override void OnLoad()
	{
		if (entityPicker != null)
		{
			string text = (string)base.Host.ViewState["SelectedEntities"];
			if (text != null && text != GetSelectedEntityString())
			{
				OnEntityChanged();
			}
		}
	}

	protected override void OnPreRender()
	{
		base.Host.ViewState["SelectedEntities"] = GetSelectedEntityString();
	}

	protected override void CreateChildControls()
	{
		entityPicker = new Microsoft.SharePoint.WebControls.EntityPicker();
		entityPicker.ID = "entityPicker";
		entityPicker.AutoPostBack = true;
		entityPicker.MultiSelect = false;
		entityPicker.AddBdcAccessorMatchValidator(BdcUtility.BdcAccessorMatchValidators.ValidateEntitySecurity);
		TableBuilder tableBuilder = new TableBuilder();
		tableBuilder.AddRow(entityPicker, base.Host.CreateRequiredValueMarkerLabel());
		base.Host.Controls.Add(tableBuilder.Table);
		entityRequiredValidator = base.Host.CreateCustomValidator();
		entityRequiredValidator.ServerValidate += entityRequiredValidator_ServerValidate;
	}

	protected void SyncChanges(string systemInstanceName, string entityName, string entityNameSpace)
	{
		if (string.IsNullOrEmpty(systemInstanceName) || string.IsNullOrEmpty(entityName))
		{
			return;
		}
		try
		{
			selectedSystemInstance = BdcUtility.GetLobSystemInstance(MetadataCatalog, entityNameSpace, entityName, systemInstanceName);
			if (selectedSystemInstance != null)
			{
				selectedEntity = BdcUtility.GetEntity(MetadataCatalog, entityNameSpace, entityName);
				if (selectedEntity != null)
				{
					base.Host.EnsureChildControls();
					entityPicker.PickedValue = new Pair<ILobSystemInstance, IEntity>(selectedSystemInstance, selectedEntity);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(947545964u, ULSCat.msoulscat_SPS_BusinessData, ex);
			selectedSystemInstance = null;
			selectedEntity = null;
		}
	}

	private void EnsureSelectedEntity()
	{
		if (selectedEntity == null || selectedSystemInstance == null)
		{
			base.Host.EnsureChildControls();
			Pair<ILobSystemInstance, IEntity> pickedValue = entityPicker.PickedValue;
			if (pickedValue.First != null && pickedValue.Second != null)
			{
				selectedSystemInstance = pickedValue.First;
				selectedEntity = pickedValue.Second;
			}
		}
	}

	private string GetSelectedEntityString()
	{
		base.Host.EnsureChildControls();
		entityPicker.Validate();
		StringBuilder stringBuilder = new StringBuilder();
		foreach (PickerEntity entity in entityPicker.Entities)
		{
			stringBuilder.Append(entity.Key).Append(';');
		}
		return stringBuilder.ToString();
	}

	private void entityRequiredValidator_ServerValidate(object source, ServerValidateEventArgs args)
	{
		entityPicker.Validate();
		args.IsValid = entityPicker.PickedValue.Second != null;
	}
}
