using System;
using System.Collections;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:BusinessDataFilterWebPart")]
public sealed class BusinessDataFilterWebPart : MultiValuedUserInputFilterWebPart, IVersioningPersonalizable
{
	private const string O12_NAME_OF_THE_BDCENTITYNAME_PROPERTY = "EntityName";

	private Microsoft.SharePoint.WebControls.ItemPicker bdcSearchPicker;

	private string bdcEntityName;

	private string bdcSystemInstanceName;

	private string bdcValueFieldName;

	private string bdcEntityNamespace;

	private string bdcDescriptionFieldName;

	private IEntity bdcEntity;

	private ILobSystemInstance bdcSystemInstance;

	private IMetadataCatalog metadataCatalog;

	private bool autoPostBack;

	private string[] cachedExternals;

	private FilterValuePair cachedFilterValue;

	private ResolutionResult cachedResolution;

	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string BdcEntityNamespace
	{
		get
		{
			return bdcEntityNamespace;
		}
		set
		{
			bdcEntityNamespace = value;
			bdcEntity = null;
		}
	}

	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string FinderName { get; set; }

	public override bool AllowEmptyValue => true;

	public override bool AllowMultipleValues => false;

	[WebBrowsable(false)]
	[WebPartStorage(Storage.None)]
	protected override bool AutoPostBack
	{
		get
		{
			return autoPostBack;
		}
		set
		{
			autoPostBack = value;
			if (bdcSearchPicker != null)
			{
				bdcSearchPicker.AutoPostBack = value;
			}
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	[WebPartStorage(Storage.Shared)]
	public string BdcEntityName
	{
		get
		{
			return bdcEntityName;
		}
		set
		{
			bdcEntityName = value;
			bdcEntity = null;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	[WebPartStorage(Storage.Shared)]
	public string SystemInstanceName
	{
		get
		{
			return bdcSystemInstanceName;
		}
		set
		{
			bdcSystemInstanceName = value;
			bdcSystemInstance = null;
			bdcEntity = null;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	[WebPartStorage(Storage.Shared)]
	public string ValueFieldName
	{
		get
		{
			return bdcValueFieldName;
		}
		set
		{
			bdcValueFieldName = value;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	[WebPartStorage(Storage.Shared)]
	public string DescriptionFieldName
	{
		get
		{
			return bdcDescriptionFieldName;
		}
		set
		{
			bdcDescriptionFieldName = value;
		}
	}

	public override bool FilterConfigured
	{
		get
		{
			if (!string.IsNullOrEmpty(bdcEntityName) && !string.IsNullOrEmpty(bdcSystemInstanceName) && !string.IsNullOrEmpty(bdcEntityNamespace) && !string.IsNullOrEmpty(bdcValueFieldName))
			{
				return base.FilterConfigured;
			}
			return false;
		}
	}

	protected override bool ShouldResolveOnServer => true;

	protected override string UpdateSelectedValuesScript
	{
		get
		{
			EnsureChildControls();
			return "void";
		}
	}

	private IEntity Entity
	{
		get
		{
			if (bdcEntity == null && !string.IsNullOrEmpty(BdcEntityNamespace) && !string.IsNullOrEmpty(BdcEntityName))
			{
				ILobSystemInstance systemInstance = SystemInstance;
				if (systemInstance != null)
				{
					bdcEntity = BdcUtility.GetEntity(MetadataCatalog, BdcEntityNamespace, BdcEntityName);
				}
			}
			return bdcEntity;
		}
	}

	private ILobSystemInstance SystemInstance
	{
		get
		{
			if (bdcSystemInstance == null && !string.IsNullOrEmpty(SystemInstanceName) && !string.IsNullOrEmpty(BdcEntityName) && !string.IsNullOrEmpty(BdcEntityNamespace))
			{
				bdcSystemInstance = BdcUtility.GetLobSystemInstance(MetadataCatalog, BdcEntityNamespace, BdcEntityName, SystemInstanceName);
			}
			return bdcSystemInstance;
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

	public override void ClearCachedState()
	{
		ClearChildState();
		if (bdcSearchPicker != null)
		{
			bdcSearchPicker.Entities.Clear();
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		if (FilterConfigured)
		{
			CreateSearchPicker();
		}
	}

	protected override void AddCustomEditorControls(ICustomEditorPart customEditorPart)
	{
		base.AddCustomEditorControls(customEditorPart);
		ControlCollection controlCollection = customEditorPart.EnsureGrouping(string.Empty);
		SlicerEntityEditor slicerEntityEditor = new SlicerEntityEditor();
		controlCollection.Add(slicerEntityEditor);
		controlCollection.Add(new BdcFinderColumnEditor(slicerEntityEditor));
		controlCollection.Add(new BdcValueColumnEditor(slicerEntityEditor));
		controlCollection.Add(new BdcDescriptionColumnEditor(slicerEntityEditor));
		controlCollection.Add(new BdcPickerTypeEditor(slicerEntityEditor));
		ControlCollection controlCollection2 = customEditorPart.EnsureGrouping(StringResourceManager.GetString(LocStringId.Filters_AdvancedFilterOptionsCategoryLabel));
		controlCollection2.Add(new SlicerDefaultItemPicker(slicerEntityEditor));
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		EnsureChildControls();
		ConfigureSearchPicker();
		if (bdcSearchPicker != null)
		{
			bdcSearchPicker.Width = base.FilterMainControlWidth;
			if (bdcSearchPicker.Entities.Count == 0 && base.ShouldUseDefaultValues)
			{
				selectedDefaultValues = true;
				FilterValuePair[] effectiveDefaultValuePairs = GetEffectiveDefaultValuePairs();
				if (effectiveDefaultValuePairs != null)
				{
					string[] externalValues = GetExternalValues();
					string key;
					if (externalValues.Length == 1 && externalValues[0] != null && EntityInstanceIdEncoder.IsEncodedIdentifier(externalValues[0]))
					{
						key = externalValues[0];
					}
					else
					{
						object[] identifierValues = GetIdentifierValues(Entity.GetIdentifiers(), externalValues);
						key = EntityInstanceIdEncoder.EncodeEntityInstanceId(identifierValues);
					}
					PickerEntity pickerEntity = new PickerEntity();
					pickerEntity.Key = key;
					pickerEntity.DisplayText = effectiveDefaultValuePairs[0].Description;
					pickerEntity.IsResolved = true;
					ArrayList arrayList = new ArrayList(1);
					arrayList.Add(pickerEntity);
					bdcSearchPicker.UpdateEntities(arrayList);
				}
			}
		}
		if (bdcSearchPicker != null)
		{
			bdcSearchPicker.Visible = true;
		}
		base.OnPreRender(e);
	}

	protected override string[] GetUserSelectedValues()
	{
		if (!FilterConfigured)
		{
			return null;
		}
		EnsureChildControls();
		bdcSearchPicker.Validate();
		foreach (object entity in bdcSearchPicker.Entities)
		{
			if (entity is PickerEntity { IsResolved: not false } pickerEntity)
			{
				string valueString = SPSlicerBaseWebPart.GetValueString(pickerEntity.EntityData[bdcValueFieldName]);
				return new string[1] { valueString };
			}
		}
		return null;
	}

	protected override string[] GetUserSelectedExternalValues()
	{
		if (bdcSearchPicker != null)
		{
			bdcSearchPicker.Validate();
			foreach (object entity in bdcSearchPicker.Entities)
			{
				if (entity is PickerEntity { IsResolved: not false } pickerEntity)
				{
					return new string[1] { pickerEntity.Key };
				}
			}
		}
		return null;
	}

	private void ConfigureSearchPicker()
	{
		if (!FilterConfigured)
		{
			return;
		}
		EnsureChildControls();
		CreateSearchPicker();
		Microsoft.SharePoint.WebControls.ItemPicker itemPicker = bdcSearchPicker;
		itemPicker.MultiSelect = AllowMultipleSelections;
		itemPicker.AutoPostBack = autoPostBack;
		itemPicker.OnValueChangedClientScript = "SetApplyFiltersToActiveIfPresent();";
		itemPicker.CheckButtonImageName = "/_layouts/images/FilterResolve.gif";
		string text = bdcValueFieldName;
		string text2 = bdcDescriptionFieldName;
		if (string.IsNullOrEmpty(text))
		{
			ULS.SendTraceTag(947483002u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Filter '{0}' is configured with column '{1}', which could not be found on entity '{2}' ({3}). The entity may no longer exist or may have changed since the filter was originally configured.", base.FilterName, text, BdcEntityName, SystemInstanceName);
			base.MessagePanel.AddMessage(MessageKind.Error, LocStringId.BDCDataSourceView_ObjectNotFound_Error);
			base.Controls.Remove(bdcSearchPicker);
			bdcSearchPicker = null;
			return;
		}
		Microsoft.SharePoint.WebControls.ItemPickerExtendedData itemPickerExtendedData = new Microsoft.SharePoint.WebControls.ItemPickerExtendedData();
		itemPickerExtendedData.EntityName = Entity.Name;
		itemPickerExtendedData.SystemInstanceName = SystemInstance.Name;
		itemPickerExtendedData.EntityNamespace = Entity.Namespace;
		if (string.IsNullOrEmpty(text2))
		{
			itemPickerExtendedData.PrimaryColumnName = text;
			itemPickerExtendedData.SetSecondaryColumnNames(new string[0]);
		}
		else
		{
			itemPickerExtendedData.PrimaryColumnName = text2;
			itemPickerExtendedData.SetSecondaryColumnNames(new string[1] { text });
		}
		itemPicker.ExtendedData = itemPickerExtendedData;
		itemPicker.Enabled = true;
	}

	private void CreateSearchPicker()
	{
		Microsoft.SharePoint.WebControls.ItemPicker itemPicker = bdcSearchPicker;
		if (itemPicker == null)
		{
			itemPicker = new Microsoft.SharePoint.WebControls.ItemPicker();
			Microsoft.SharePoint.WebControls.ItemPickerExtendedData extendedData = new Microsoft.SharePoint.WebControls.ItemPickerExtendedData();
			itemPicker.ExtendedData = extendedData;
			itemPicker.ID = "SearchPicker";
			itemPicker.Enabled = false;
			bdcSearchPicker = itemPicker;
			base.Controls.Add(bdcSearchPicker);
		}
	}

	internal IView GetBdcView(IEntity entity)
	{
		if (string.IsNullOrEmpty(FinderName))
		{
			return entity.GetDefaultSpecificFinderView();
		}
		return entity.GetSpecificFinderView(FinderName);
	}

	protected override string[] ExternalValuesToFilterValues(string[] externalValues)
	{
		if (externalValues != null && externalValues.Length != 0 && ResolveExternalValues(externalValues, out var resolvedPairs) == ResolutionResult.Success)
		{
			return new string[1] { resolvedPairs[0].Value };
		}
		return null;
	}

	protected override ResolutionResult ResolveExternalValues(string[] externalValues, out FilterValuePair[] resolvedPairs)
	{
		resolvedPairs = null;
		if (cachedExternals != null && cachedExternals.Length == externalValues.Length)
		{
			bool flag = true;
			for (int i = 0; i < cachedExternals.Length; i = checked(i + 1))
			{
				if (!string.Equals(cachedExternals[i], externalValues[i], StringComparison.Ordinal))
				{
					flag = false;
					break;
				}
			}
			if (flag)
			{
				if (cachedResolution != ResolutionResult.Success)
				{
					return cachedResolution;
				}
				resolvedPairs = new FilterValuePair[1] { cachedFilterValue };
				return ResolutionResult.Success;
			}
		}
		if (Entity == null)
		{
			cachedResolution = ResolutionResult.Error;
			return cachedResolution;
		}
		if (cachedExternals == null || cachedExternals.Length != externalValues.Length)
		{
			cachedExternals = new string[externalValues.Length];
		}
		try
		{
			IIdentifierCollection identifiers = Entity.GetIdentifiers();
			if (externalValues.Length == 1)
			{
				string text = externalValues[0];
				if (text != null && EntityInstanceIdEncoder.IsEncodedIdentifier(text))
				{
					try
					{
						object[] array = EntityInstanceIdEncoder.DecodeEntityInstanceId(text);
						if (identifiers.Count == array.Length)
						{
							IView bdcView = GetBdcView(Entity);
							if (bdcView == null)
							{
								throw new ArgumentException("Can not get the specified Finder view");
							}
							IEntityInstance iei = BdcUtility.FindEntity(Entity, bdcView.Name, array, SystemInstance);
							resolvedPairs = GetFilterValuePairs(iei);
						}
					}
					catch (ObjectNotFoundException)
					{
					}
					catch (Exception ex2)
					{
						ULS.SendExceptionTag(947206242u, ULSCat.msoulscat_SPS_BusinessData, ex2, "Failed to resolve external value '{0}' for entity {1}", (text == null) ? "[NULL]" : text, BdcEntityName);
					}
				}
			}
			if (resolvedPairs == null)
			{
				try
				{
					if (identifiers.Count == externalValues.Length)
					{
						object[] identifierValues = GetIdentifierValues(identifiers, externalValues);
						IEntityInstance iei2 = Entity.FindSpecific(new Identity(identifierValues), SystemInstance);
						resolvedPairs = GetFilterValuePairs(iei2);
					}
				}
				catch (ObjectNotFoundException)
				{
				}
				catch (InvalidCastException)
				{
				}
				catch (FormatException)
				{
				}
				catch (OverflowException)
				{
				}
				catch (Exception ex7)
				{
					ULS.SendExceptionTag(947352377u, ULSCat.msoulscat_SPS_BusinessData, ex7, "Failed to resolve external value(s) '{0}' for entity {1}", ExternalValuesToErrorString(externalValues), BdcEntityName);
				}
				if (resolvedPairs == null)
				{
					externalValues.CopyTo(cachedExternals, 0);
					cachedResolution = ResolutionResult.InvalidValue;
					return cachedResolution;
				}
			}
			externalValues.CopyTo(cachedExternals, 0);
			cachedFilterValue = resolvedPairs[0];
			cachedResolution = ResolutionResult.Success;
			return cachedResolution;
		}
		catch (Exception ex8)
		{
			ULS.SendExceptionTag(947206244u, ULSCat.msoulscat_SPS_BusinessData, ex8);
			cachedResolution = ResolutionResult.Error;
			return cachedResolution;
		}
	}

	protected override string SerializeConfiguration()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("SystemInstanceName=" + SystemInstanceName + ";");
		stringBuilder.Append("EntityNamespace=" + BdcEntityNamespace + ";");
		stringBuilder.Append("EntityName=" + BdcEntityName + ";");
		stringBuilder.Append("ValueFieldName=" + ValueFieldName + ";");
		return stringBuilder.ToString();
	}

	private FilterValuePair[] GetFilterValuePairs(IEntityInstance iei)
	{
		object obj = iei[string.IsNullOrEmpty(DescriptionFieldName) ? ValueFieldName : DescriptionFieldName];
		string description = ((obj == null) ? null : Convert.ToString(obj, CultureInfo.CurrentCulture));
		return new FilterValuePair[1]
		{
			new FilterValuePair(SPSlicerBaseWebPart.GetValueString(iei[ValueFieldName]), description)
		};
	}

	private static object[] GetIdentifierValues(IIdentifierCollection ids, string[] stringValues)
	{
		object[] array = new object[ids.Count];
		for (int i = 0; i < array.Length; i = checked(i + 1))
		{
			array[i] = StringUtils.ChangeType(stringValues[i], ids[i].IdentifierType, CultureInfo.CurrentCulture);
		}
		return array;
	}

	private static string ExternalValuesToErrorString(string[] values)
	{
		StringBuilder stringBuilder = new StringBuilder();
		for (int i = 0; i < values.Length; i = checked(i + 1))
		{
			if (i != 0)
			{
				stringBuilder.Append(',');
			}
			stringBuilder.Append((values[i] == null) ? "[NULL]" : values[i]);
		}
		return stringBuilder.ToString();
	}

	public new void Load(IDictionary unknownProperties)
	{
		if (PerformUpgrade(unknownProperties) && base.WebPartManager != null)
		{
			SetPersonalizationDirty();
		}
	}

	private bool PerformUpgrade(IDictionary unknownProperties)
	{
		bool flag = false;
		ULS.SendTraceTag(964322666u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, string.Format("Upgrading of BDC Filter Webpart - Performing upgrade start", BdcEntityName));
		foreach (DictionaryEntry unknownProperty in unknownProperties)
		{
			string text = (string)unknownProperty.Key;
			if (text == "EntityName")
			{
				BdcEntityName = (string)unknownProperty.Value;
				ULS.SendTraceTag(964322667u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, $"Upgrading of BDC Filter Webpart - BdcEntityName is set to:{BdcEntityName}");
				flag = true;
			}
		}
		if (string.IsNullOrEmpty(BdcEntityNamespace) && !string.IsNullOrEmpty(SystemInstanceName) && flag)
		{
			ILobSystem lobSystemOfInstanceBeforeUpgrade = BdcUtility.GetLobSystemOfInstanceBeforeUpgrade(SystemInstanceName);
			if (lobSystemOfInstanceBeforeUpgrade != null)
			{
				BdcEntityNamespace = lobSystemOfInstanceBeforeUpgrade.Name;
				flag = true;
				ULS.SendTraceTag(964322668u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, $"Upgrading of BDC Filter Webpart - Namespace for the entity is set to:{BdcEntityNamespace}");
			}
		}
		if (!flag)
		{
			ULS.SendTraceTag(964322669u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Upgrading of BDC Filter Webpart - Nothing was changed.");
		}
		return flag;
	}
}
