using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization.Formatters.Binary;
using System.Security.Permissions;
using System.Web;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.Office.Server.Security;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a control that allows users to select a specific instance of an entity.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Designer(typeof(SPControlDesigner))]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ItemPicker : EntityEditorWithPicker, IDesignerEventAccessor
{
	internal const string SystemParamName = "System";

	internal const string EntityParamName = "Entity";

	internal const string IdColumnParamName = "IdColumn";

	internal const string PrimaryColumnParamName = "PrimaryColumn";

	internal const string SecondaryColumnsParamName = "SecondaryColumns";

	internal const string UsedForDisambiguationPropertyName = "UsedForDisambiguation";

	private List<IEntityInstance> CurrentMatches;

	private bool preserveComplexTypes;

	private ItemPickerExtendedData extendedData;

	private string itemPickerErrorMessage;

	private IMetadataCatalog metadataCatalog;

	private ILobSystemInstance lobSystemInstance;

	private IEntity bdcEntity;

	public override string CheckItemToolTip => SPResource.GetString("BusinessDataItemPicker_ResolveButtonToolTip");

	public override string BrowseButtonToolTip => SPResource.GetString("BusinessDataItemPicker_BrowseButtonToolTip");

	public override string CssClass
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			string cssClass = base.CssClass;
			if (string.IsNullOrEmpty(cssClass))
			{
				return "ms-usereditor";
			}
			return cssClass;
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		set
		{
			base.CssClass = value;
		}
	}

	public bool PreserveComplexTypes
	{
		get
		{
			return preserveComplexTypes;
		}
		set
		{
			preserveComplexTypes = value;
		}
	}

	public string SystemInstanceName => ExtendedData.SystemInstanceName;

	public string EntityName => ExtendedData.EntityName;

	public string EntityNamespace => ExtendedData.EntityNamespace;

	public bool UsesFileBackedMetadataCatalog => ExtendedData.UsesFileBackedMetadataCatalog;

	internal IMetadataCatalog MetadataCatalog
	{
		get
		{
			if (metadataCatalog == null)
			{
				metadataCatalog = (UsesFileBackedMetadataCatalog ? BdcClientUtil.GetFileBackedMetadataCatalog(SPContext.Current.Web) : BdcClientUtil.MetadataCatalog);
			}
			return metadataCatalog;
		}
	}

	private ILobSystemInstance SystemInstance
	{
		get
		{
			if (lobSystemInstance == null)
			{
				lobSystemInstance = BdcEntity.GetLobSystem().GetLobSystemInstances()[SystemInstanceName];
			}
			return lobSystemInstance;
		}
	}

	private IEntity BdcEntity
	{
		get
		{
			if (bdcEntity == null)
			{
				bdcEntity = BdcClientUtil.GetEntity(MetadataCatalog, EntityNamespace, EntityName);
			}
			return bdcEntity;
		}
	}

	public string PrimaryColumnName => ExtendedData.PrimaryColumnName;

	/// <summary>Returns or sets the extended data that is associated with a specific ItemPicker user control.</summary>
	/// <returns>Returns <see cref="T:Microsoft.SharePoint.WebControls.ItemPickerExtendedData" />.</returns>
	public ItemPickerExtendedData ExtendedData
	{
		get
		{
			if (extendedData == null)
			{
				if (base.CustomProperty == null)
				{
					throw new InvalidOperationException();
				}
				byte[] buffer = Convert.FromBase64String(base.CustomProperty);
				BinaryFormatter binaryFormatter = new BinaryFormatter();
				using MemoryStream serializationStream = new MemoryStream(buffer);
				Type[] allowList = new Type[1] { typeof(ItemPickerExtendedData) };
				if (!SafeSerialization.IsSafeBinaryFormatterStreamWithAllowList(serializationStream, allowList))
				{
					throw new InvalidOperationException();
				}
				extendedData = (ItemPickerExtendedData)binaryFormatter.Deserialize(serializationStream);
			}
			return extendedData;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			BinaryFormatter binaryFormatter = new BinaryFormatter();
			MemoryStream memoryStream = new MemoryStream();
			binaryFormatter.Serialize(memoryStream, value);
			memoryStream.Close();
			base.CustomProperty = Convert.ToBase64String(memoryStream.GetBuffer());
		}
	}

	public override string NoMatchesText => SPResource.GetString("BusinessDataItemPicker_NoMatches_Text");

	public override string MoreItemsText => SPResource.GetString("BusinessDataItemPicker_MoreItems_Text");

	public ItemPicker()
	{
		char[] entitySeparators = new char[1];
		base.EntitySeparators = entitySeparators;
		base.PickerDialogType = typeof(ItemPickerDialog);
		string text = "/" + SPUtility.ContextLayoutsFolder + "/images/";
		base.CheckButtonImageName = text + "EntityInstanceResolver.png";
		BrowseButtonImageName = text + "EntityInstancePicker.png";
		DisabledCheckNamesButtonImageName = text + "DisEntityInstanceResolver.png";
		DisabledBrowseButtonImageName = text + "DisEntityInstancePicker.png";
		DialogImage = text + "bizpicker.gif";
		DialogTitle = SPResource.GetString("BusinessDataItemPicker_DialogTitle_StaticText");
		base.Title = SPResource.GetString("BusinessDataItemPicker_PickerTextBoxToolTip");
		base.ShowEntityDisplayTextInTextBox = true;
		base.DoEncodeErrorMessage = false;
	}

	private ITypeDescriptor GetDefaultSpecificFinderViewTypeDescriptor(IEntity entity, string columnName)
	{
		ITypeDescriptor result = null;
		foreach (IField field in entity.GetDefaultSpecificFinderView().Fields)
		{
			if (field.Name == columnName)
			{
				result = field.TypeDescriptor;
				break;
			}
		}
		return result;
	}

	public string[] GetSecondaryColumnNames()
	{
		return ExtendedData.GetSecondaryColumnNames();
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (!Enabled)
		{
			return;
		}
		try
		{
			string format = SPResource.GetString("BusinessDataItemPicker_DialogTitle_Text");
			string text = "";
			text = ((!BdcEntity.ContainsLocalizedDisplayName()) ? BdcEntity.GetDefaultDisplayName() : BdcEntity.GetLocalizedDisplayName());
			DialogTitle = string.Format(CultureInfo.InvariantCulture, format, new object[1] { text });
		}
		catch (MetadataException ex)
		{
			ULS.SendTraceTag(892498540u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.High, ex.ToString());
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(892498541u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Unexpected, "Failure loading item picker. {0}", ex2);
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		bool enableBrowse = false;
		try
		{
			enableBrowse = BdcEntity.GetMethodInstances(MethodInstanceType.Finder).Count > 0;
		}
		catch (MetadataException ex)
		{
			ULS.SendTraceTag(1668903477u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.High, "Failure rendering item picker. {0}", ex.ToString());
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1668903478u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Unexpected, "Failure rendering item picker. {0}", ex2.ToString());
		}
		base.EnableBrowse = enableBrowse;
		base.OnPreRender(e);
	}

	public override void Validate()
	{
		base.Validate();
		if (!base.IsValid)
		{
			if (base.Entities.Count == 0 && !base.AllowEmpty)
			{
				base.ErrorMessage = SPResource.GetString("BusinessDataItemPicker_MissingRequiredField");
			}
			else if (!string.IsNullOrEmpty(itemPickerErrorMessage))
			{
				base.ErrorMessage = itemPickerErrorMessage;
			}
			else if (PreferContentEditableDiv)
			{
				base.ErrorMessage = SPResource.GetString("BusinessDataItemPicker_NoExactMatch_IE");
			}
			else if (base.UseContentEditableControl)
			{
				base.ErrorMessage = SPResource.GetString("BusinessDataItemPicker_NoExactMatch_IE");
			}
			else
			{
				base.ErrorMessage = SPResource.GetString("BusinessDataItemPicker_NoExactMatch");
			}
		}
	}

	public override PickerEntity ValidateEntity(PickerEntity pe)
	{
		bool isSpecificInstance = false;
		bool isAuthenticationFailure = false;
		AuthenticationException authenticationException = null;
		if (pe == null)
		{
			throw new ArgumentNullException("pe");
		}
		IEntityInstance entityInstance = null;
		CurrentMatches = new List<IEntityInstance>();
		if (!string.IsNullOrEmpty(pe.Key))
		{
			try
			{
				if (Microsoft.SharePoint.BusinessData.Infrastructure.EntityInstanceIdEncoder.IsEncodedIdentifier(pe.Key))
				{
					object[] identifierValues = Microsoft.SharePoint.BusinessData.Infrastructure.EntityInstanceIdEncoder.DecodeEntityInstanceId(pe.Key);
					entityInstance = BdcEntity.FindSpecific(new Identity(identifierValues), SystemInstance);
					isSpecificInstance = true;
					CurrentMatches.Add(entityInstance);
				}
			}
			catch (AuthenticationException ex)
			{
				ULS.SendTraceTag(1701476400u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.High, ex.ToString());
				isAuthenticationFailure = true;
				authenticationException = ex;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(892498542u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.High, ex2.ToString());
			}
		}
		if (entityInstance == null && !isAuthenticationFailure)
		{
			try
			{
				IIdentifierCollection identifiers = BdcEntity.GetIdentifiers();
				Type identifierType = identifiers[0].IdentifierType;
				entityInstance = BdcEntity.FindSpecific(new Identity(BdcClientUtil.ChangeValueType(pe.DisplayText, identifierType, CultureInfo.CurrentCulture)), SystemInstance);
				isSpecificInstance = true;
				CurrentMatches.Add(entityInstance);
			}
			catch (AuthenticationException ex3)
			{
				ULS.SendTraceTag(1701476401u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Medium, "ItemPicker: AuthenticationException occurred while calling FindSpecific: " + ex3.ToString());
				isAuthenticationFailure = true;
				authenticationException = ex3;
			}
			catch (Exception ex4)
			{
				ULS.SendTraceTag(892498543u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Medium, "ItemPicker: Exception occurred while calling FindSpecific: " + ex4.ToString());
			}
		}
		if (entityInstance == null && !isAuthenticationFailure)
		{
			IFilterCollection defaultFinderFilters = BdcEntity.GetDefaultFinderFilters();
			foreach (FilterBase item in defaultFinderFilters)
			{
				if (BdcClientUtil.FilterIsComparisonEqualsFilter(item) && item.FilterDescriptor.GetProperties().ContainsKey("UsedForDisambiguation"))
				{
					try
					{
						ComparisonFilter comparisonFilter = (ComparisonFilter)item;
						object value = comparisonFilter.Value;
						comparisonFilter.Value = BdcClientUtil.ChangeValueType(pe.DisplayText, comparisonFilter.GetValueType(), CultureInfo.CurrentCulture);
						TryFindFiltered(defaultFinderFilters, out isAuthenticationFailure, out authenticationException);
						comparisonFilter.Value = value;
					}
					catch (FormatException)
					{
					}
				}
			}
			if (1 == CurrentMatches.Count)
			{
				entityInstance = CurrentMatches[0];
			}
		}
		if (entityInstance == null && !isAuthenticationFailure)
		{
			IFilterCollection defaultFinderFilters2 = BdcEntity.GetDefaultFinderFilters();
			int count = defaultFinderFilters2.Count;
			for (int i = 0; i < count; i++)
			{
				defaultFinderFilters2 = BdcEntity.GetDefaultFinderFilters();
				IFilter filter = defaultFinderFilters2[i];
				if (filter is WildcardFilter && filter.FilterDescriptor.GetProperties().ContainsKey("UsedForDisambiguation"))
				{
					string text = "*";
					WildcardFilter wildcardFilter = (WildcardFilter)filter;
					wildcardFilter.SystemIndependentValue = text + pe.DisplayText + text;
					TryFindFiltered(defaultFinderFilters2, out isAuthenticationFailure, out authenticationException);
				}
			}
			if (1 == CurrentMatches.Count)
			{
				entityInstance = CurrentMatches[0];
			}
		}
		if (isAuthenticationFailure)
		{
			pe.IsResolved = false;
			itemPickerErrorMessage = BdcClientUtil.GetAccessDeniedErrorString(authenticationException, displayCredentialsLink: true, redirect: false, openInNewWindow: true);
			return pe;
		}
		if (CurrentMatches.Count > 1)
		{
			pe.Description = SPResource.GetString("BusinessDataItemPicker_MultipleMatches_Text");
		}
		if (CurrentMatches.Count == 0)
		{
			pe.Description = SPResource.GetString("BusinessDataItemPicker_NoMatches_Text");
		}
		try
		{
			pe = EntityInstanceToPickerEntity(entityInstance, pe, isSpecificInstance);
		}
		catch (ArgumentException ex6)
		{
			ULS.SendTraceTag(1667838328u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Medium, "ItemPicker: Exception occurred while calling EntityInstanceToPickerEntity: " + ex6.ToString());
			pe.IsResolved = false;
			pe.Description = ex6.Message;
		}
		return pe;
	}

	private void TryFindFiltered(IFilterCollection fc, out bool isAuthenticationFailure, out AuthenticationException authenticationException)
	{
		isAuthenticationFailure = false;
		authenticationException = null;
		IEntityInstanceEnumerator entityInstanceEnumerator = null;
		try
		{
			try
			{
				entityInstanceEnumerator = BdcEntity.FindFiltered(fc, SystemInstance);
			}
			catch (AuthenticationException ex)
			{
				ULS.SendTraceTag(1701476402u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Medium, "ItemPicker: AuthenticationException occurred while calling FindFiltered: " + ex.ToString());
				isAuthenticationFailure = true;
				authenticationException = ex;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(892498547u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Medium, "ItemPicker: Exception occurred while calling FindFiltered: " + ex2.ToString());
			}
			if (entityInstanceEnumerator != null)
			{
				while (entityInstanceEnumerator.MoveNext())
				{
					CurrentMatches.Add(entityInstanceEnumerator.Current);
				}
			}
		}
		finally
		{
			entityInstanceEnumerator?.Close();
		}
	}

	private PickerEntity EntityInstanceToPickerEntity(IEntityInstance iei, PickerEntity pe, bool isSpecificInstance)
	{
		pe.IsResolved = iei != null;
		if (iei != null)
		{
			IList<object> identifierValues = iei.GetIdentity().GetIdentifierValues();
			object[] array = new object[identifierValues.Count];
			identifierValues.CopyTo(array, 0);
			pe.Key = Microsoft.SharePoint.BusinessData.Infrastructure.EntityInstanceIdEncoder.EncodeEntityInstanceId(array);
			if (!isSpecificInstance)
			{
				iei = BdcEntity.FindSpecific(new Identity(array), SystemInstance);
			}
			IEntity entity = iei.Entity;
			string text = null;
			bool hasComplexFormatting = false;
			if (!string.IsNullOrEmpty(PrimaryColumnName))
			{
				ITypeDescriptor defaultSpecificFinderViewTypeDescriptor = GetDefaultSpecificFinderViewTypeDescriptor(entity, PrimaryColumnName);
				string name = defaultSpecificFinderViewTypeDescriptor.Name;
				text = ((iei[Microsoft.BusinessData.Infrastructure.Util.EscapeDotNotationPath(name)] != null) ? Convert.ToString(BdcClientUtil.IfDateTimeConvertToString(iei.GetFormatted(name)), CultureInfo.CurrentCulture) : null);
				hasComplexFormatting = defaultSpecificFinderViewTypeDescriptor.GetParentTypeDescriptor().GetProperties().ContainsKey("ComplexFormatting");
			}
			else
			{
				object[] identifierValues2 = iei.GetIdentity().GetIdentifierValues();
				if (identifierValues2 != null && identifierValues2.Length > 0)
				{
					text = BdcClientUtil.ChangeType(BdcClientUtil.IfDateTimeConvertToString(identifierValues2[0]), typeof(string), CultureInfo.CurrentCulture) as string;
				}
			}
			if (string.IsNullOrEmpty(text))
			{
				text = SPResource.GetString("BusinessDataItemPicker_Blank_Text");
			}
			pe.DisplayText = text;
			if (!string.IsNullOrEmpty(PrimaryColumnName))
			{
				SetEntityData(pe.EntityData, iei, PrimaryColumnName, hasComplexFormatting);
			}
			string[] secondaryColumnNames = GetSecondaryColumnNames();
			foreach (string text2 in secondaryColumnNames)
			{
				if (!string.IsNullOrEmpty(text2))
				{
					SetEntityData(pe.EntityData, iei, text2, hasComplexFormatting);
				}
			}
		}
		return pe;
	}

	protected override void OnEntityDeserialized(PickerEntity entity)
	{
		if (PreserveComplexTypes && entity.EntityData != null)
		{
			Dictionary<string, object> dictionary = null;
			foreach (DictionaryEntry entityDatum in entity.EntityData)
			{
				string text = (string)entityDatum.Key;
				if (text.StartsWith("_", StringComparison.Ordinal))
				{
					if (dictionary == null)
					{
						dictionary = new Dictionary<string, object>();
					}
					dictionary[text.Substring(1)] = Microsoft.SharePoint.BusinessData.Infrastructure.EntityInstanceIdEncoder.DecodeEntityInstanceId((string)entityDatum.Value);
				}
			}
			if (dictionary != null)
			{
				foreach (KeyValuePair<string, object> item in dictionary)
				{
					entity.EntityData[item.Key] = item.Value;
				}
			}
		}
		base.OnEntityDeserialized(entity);
	}

	protected override PickerEntity[] ResolveErrorBySearch(string unresolvedText)
	{
		if (CurrentMatches == null || CurrentMatches.Count == 0)
		{
			return null;
		}
		PickerEntity[] array = new PickerEntity[CurrentMatches.Count];
		for (int i = 0; i < CurrentMatches.Count; i++)
		{
			PickerEntity pickerEntity = new PickerEntity();
			pickerEntity.IsResolved = true;
			array[i] = EntityInstanceToPickerEntity(CurrentMatches[i], pickerEntity, isSpecificInstance: false);
		}
		return array;
	}

	private void SetEntityData(Hashtable entityData, IEntityInstance iei, string columnName, bool hasComplexFormatting)
	{
		ITypeDescriptor defaultSpecificFinderViewTypeDescriptor = GetDefaultSpecificFinderViewTypeDescriptor(iei.Entity, columnName);
		object obj = null;
		if (defaultSpecificFinderViewTypeDescriptor != null)
		{
			string name = defaultSpecificFinderViewTypeDescriptor.Name;
			if (hasComplexFormatting && defaultSpecificFinderViewTypeDescriptor.GetProperties().ContainsKey("FormatString"))
			{
				if (PreserveComplexTypes)
				{
					obj = iei[Microsoft.BusinessData.Infrastructure.Util.EscapeDotNotationPath(name)];
					entityData["_" + columnName] = Microsoft.SharePoint.BusinessData.Infrastructure.EntityInstanceIdEncoder.EncodeEntityInstanceId(new object[1] { obj });
				}
				else
				{
					obj = iei.GetFormatted(name);
				}
			}
			else
			{
				obj = iei[Microsoft.BusinessData.Infrastructure.Util.EscapeDotNotationPath(name)];
			}
		}
		entityData[columnName] = BdcClientUtil.IfDateTimeConvertToString(obj);
	}

	/// <summary>Manually provides data to a control that the server normally provides during a postback process.</summary>
	/// <param name="spanData">A  that contains the data to load. The format of this String should be a comma-delimited list of name/value pairs.</param>
	public void LoadExternalSpanData(string spanData)
	{
		EnsureChildControls();
		NameValueCollection nameValueCollection = new NameValueCollection();
		nameValueCollection.Add("EntityEditor_SkipCallbackScriptRegistration", "true");
		HiddenSpanData.Value = spanData;
		LoadPostData("EntityEditor_SkipCallbackScriptRegistration", nameValueCollection);
	}

	public void ShowCannotBeBlankError(string errorMessage)
	{
		base.CannotBeBlankErrorMessage = errorMessage;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	void IDesignerEventAccessor.OnDesignerLoad(EventArgs e)
	{
		OnLoad(e);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	void IDesignerEventAccessor.OnDesignerPreRender(EventArgs e)
	{
		OnPreRender(e);
	}
}
