using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization.Formatters.Binary;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.HtmlControls;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.Office.Server.Security;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class EntityPicker : EntityEditorWithPicker
{
	internal static uint MatchLimit = 100u;

	private IList<Pair<ILobSystemInstance, IEntity>> currentEntityMatches = new List<Pair<ILobSystemInstance, IEntity>>();

	private BdcAccessor bdcAccessor = new BdcAccessor(MatchLimit);

	private HtmlInputHidden downlevelentitykey;

	private string cacheKey;

	private Pair<ILobSystemInstance, IEntity> cachedPickedValue = default(Pair<ILobSystemInstance, IEntity>);

	public override string CheckItemToolTip => SPResource.GetString("BusinessDataEntityPicker_ResolveButtonToolTip");

	public override string BrowseButtonToolTip => SPResource.GetString("BusinessDataEntityPicker_BrowseButtonToolTip");

	public override string MoreItemsText => SPResource.GetString("BusinessDataEntityPicker_DisambiguationPopup_MoreItems");

	public override string NoMatchesText => SPResource.GetString("BusinessDataEntityPicker_DisambiguationPopup_NoMatchingItems");

	/// <summary>Sets or returns the entity that the user chooses in the user control.</summary>
	/// <returns>Returns <see cref="T:Microsoft.BusinessData.Infrastructure.Pair`2" />.</returns>
	public Pair<ILobSystemInstance, IEntity> PickedValue
	{
		get
		{
			string text = null;
			if (base.ResolvedEntities != null && base.ResolvedEntities.Count > 0)
			{
				text = ((PickerEntity)base.ResolvedEntities[0]).Key;
			}
			if (text == cacheKey)
			{
				return cachedPickedValue;
			}
			Pair<ILobSystemInstance, IEntity> result;
			if (text != null)
			{
				string[] array = BdcClientUtil.SplitStrings(text);
				string lobSystemInstanceName = array[0];
				string entityName = array[1];
				string entityNamespace = array[2];
				IEntity entity = null;
				ILobSystemInstance lobSystemInstance = BdcClientUtil.GetLobSystemInstance(BdcClientUtil.MetadataCatalog, entityNamespace, entityName, lobSystemInstanceName, out entity);
				result = new Pair<ILobSystemInstance, IEntity>(lobSystemInstance, entity);
			}
			else
			{
				result = default(Pair<ILobSystemInstance, IEntity>);
			}
			cachedPickedValue = result;
			cacheKey = text;
			return result;
		}
		set
		{
			if (value.IsEmpty)
			{
				throw new ArgumentException("value");
			}
			PickerEntity pickerEntity = new PickerEntity();
			pickerEntity.Key = BdcClientUtil.CombineStrings(new string[3]
			{
				value.First.Name,
				value.Second.Name,
				value.Second.Namespace
			});
			pickerEntity.DisplayText = string.Format(CultureInfo.CurrentCulture, SPResource.GetString("BusinessDataFieldEditor_EntityAndSystemFormatString_Text"), new object[2]
			{
				BdcClientUtil.GetLocalizedName(value.Second),
				BdcClientUtil.GetLocalizedName(value.First)
			});
			pickerEntity.IsResolved = true;
			ArrayList arrayList = new ArrayList();
			arrayList.Add(pickerEntity);
			UpdateEntities(arrayList);
			cacheKey = null;
		}
	}

	internal EntityPickerExtendedData EntityPickerExtendedData
	{
		get
		{
			if (base.CustomProperty == null)
			{
				throw new InvalidOperationException();
			}
			byte[] buffer = Convert.FromBase64String(base.CustomProperty);
			BinaryFormatter binaryFormatter = new BinaryFormatter();
			EntityPickerExtendedData entityPickerExtendedData = null;
			using MemoryStream serializationStream = new MemoryStream(buffer);
			Type[] allowList = new Type[1] { typeof(EntityPickerExtendedData) };
			if (!SafeSerialization.IsSafeBinaryFormatterStreamWithAllowList(serializationStream, allowList))
			{
				throw new InvalidOperationException();
			}
			return (EntityPickerExtendedData)binaryFormatter.Deserialize(serializationStream);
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

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.EntityPicker" /> class.</summary>
	public EntityPicker()
	{
		char[] entitySeparators = new char[1];
		base.EntitySeparators = entitySeparators;
		base.MultiSelect = false;
		base.PickerDialogType = typeof(EntityPickerDialog);
		EntityPickerExtendedData = new EntityPickerExtendedData();
		string text = "/" + SPUtility.ContextLayoutsFolder + "/images/";
		base.CheckButtonImageName = text + "EntityResolver.png";
		BrowseButtonImageName = text + "EntityPicker.png";
		DisabledCheckNamesButtonImageName = text + "DisEntityResolver.png";
		DisabledBrowseButtonImageName = text + "DisEntityPicker.png";
		DialogImage = text + "bizpicker.gif";
		base.Title = SPResource.GetString("BusinessDataEntityPicker_PickerTextBoxToolTip");
		DialogTitle = SPResource.GetString("BusinessDataEntityPicker_PickerDialogTitle");
		base.ShowEntityDisplayTextInTextBox = true;
		base.ShowErrorPlaceHolder = false;
	}

	protected override void CreateChildControls()
	{
		ClearChildViewState();
		base.CreateChildControls();
		downlevelentitykey = new HtmlInputHidden();
		downlevelentitykey.ID = "downlevelentitykey";
		Controls.Add(downlevelentitykey);
	}

	protected override void OnPreRender(EventArgs e)
	{
		CssRegistration.Register(this, "Themable/layouts.css");
		base.OnPreRender(e);
	}

	/// <summary>Adds a <see cref="Microsoft.SharePoint.WebControls.BdcAccessor.Validator" /> to the control that the control uses to validate entities against the business data source catalog.</summary>
	/// <param name="validator">The validator to add.</param>
	public void AddBdcAccessorMatchValidator(BdcAccessor.Validator validator)
	{
		bdcAccessor.AddMatchValidator(validator);
		EntityPickerExtendedData entityPickerExtendedData = EntityPickerExtendedData;
		if (entityPickerExtendedData == null)
		{
			entityPickerExtendedData = new EntityPickerExtendedData();
		}
		entityPickerExtendedData.Validators.Add(validator);
		EntityPickerExtendedData = entityPickerExtendedData;
	}

	public override void Validate()
	{
		base.Validate();
		if (!base.IsValid)
		{
			if (base.Entities.Count == 0 && !base.AllowEmpty)
			{
				base.ErrorMessage = SPResource.GetString("BusinessDataEntityPicker_MissingRequiredField");
			}
			else if (PreferContentEditableDiv)
			{
				base.ErrorMessage = SPResource.GetString("BusinessDataEntityPicker_NoExactMatch_IE");
			}
			else if (base.UseContentEditableControl)
			{
				base.ErrorMessage = SPResource.GetString("BusinessDataEntityPicker_NoExactMatch_IE");
			}
			else
			{
				base.ErrorMessage = SPResource.GetString("BusinessDataEntityPicker_NoExactMatch");
			}
		}
	}

	public override PickerEntity ValidateEntity(PickerEntity pickerEntityNeedingValidation)
	{
		if (!pickerEntityNeedingValidation.IsResolved)
		{
			if (!string.IsNullOrEmpty(pickerEntityNeedingValidation.Key) && pickerEntityNeedingValidation.Key.Equals(pickerEntityNeedingValidation.DisplayText))
			{
				try
				{
					string[] array = BdcClientUtil.SplitStrings(pickerEntityNeedingValidation.Key);
					if (array.Length == 3)
					{
						string lobSystemInstanceName = array[0];
						string entityName = array[1];
						string entityNamespace = array[2];
						IEntity entity = null;
						ILobSystemInstance lobSystemInstance = BdcClientUtil.GetLobSystemInstance(BdcClientUtil.MetadataCatalog, entityNamespace, entityName, lobSystemInstanceName, out entity);
						pickerEntityNeedingValidation.DisplayText = string.Format(CultureInfo.CurrentCulture, SPResource.GetString("BusinessDataFieldEditor_EntityAndSystemFormatString_Text"), new object[2]
						{
							BdcClientUtil.GetLocalizedName(entity),
							BdcClientUtil.GetLocalizedName(lobSystemInstance)
						});
						pickerEntityNeedingValidation.IsResolved = true;
						return pickerEntityNeedingValidation;
					}
				}
				catch
				{
				}
			}
			bool matchLimitExceeded = false;
			currentEntityMatches = bdcAccessor.FindMatching(pickerEntityNeedingValidation.DisplayText, out matchLimitExceeded);
			if (matchLimitExceeded)
			{
				pickerEntityNeedingValidation.Description = SPResource.GetString("BusinessDataEntityPicker_TooManyMatches_HoverOverRedUnderlinedText");
			}
			else if (currentEntityMatches.Count > 1)
			{
				pickerEntityNeedingValidation.Description = SPResource.GetString("BusinessDataEntityPicker_MultipleMatches_HoverOverRedUnderlinesText");
			}
			else if (currentEntityMatches.Count == 0)
			{
				pickerEntityNeedingValidation.Description = SPResource.GetString("BusinessDataEntityPicker_NoMatches_HoverOverRedUnderlinedText");
			}
			else if (currentEntityMatches.Count == 1)
			{
				pickerEntityNeedingValidation.IsResolved = true;
				pickerEntityNeedingValidation.Key = BdcClientUtil.CombineStrings(new string[3]
				{
					currentEntityMatches[0].First.Name,
					currentEntityMatches[0].Second.Name,
					currentEntityMatches[0].Second.Namespace
				});
				pickerEntityNeedingValidation.DisplayText = string.Format(CultureInfo.CurrentCulture, SPResource.GetString("BusinessDataFieldEditor_EntityAndSystemFormatString_Text"), new object[2]
				{
					BdcClientUtil.GetLocalizedName(currentEntityMatches[0].Second),
					BdcClientUtil.GetLocalizedName(currentEntityMatches[0].First)
				});
			}
		}
		return pickerEntityNeedingValidation;
	}

	protected override PickerEntity[] ResolveErrorBySearch(string unresolvedText)
	{
		if (currentEntityMatches.Count == 0 || string.IsNullOrEmpty(unresolvedText))
		{
			return null;
		}
		PickerEntity[] array = new PickerEntity[currentEntityMatches.Count];
		for (int i = 0; i < array.Length; i++)
		{
			PickerEntity pickerEntity = new PickerEntity();
			pickerEntity.IsResolved = true;
			pickerEntity.Key = BdcClientUtil.CombineStrings(new string[3]
			{
				currentEntityMatches[i].First.Name,
				currentEntityMatches[i].Second.Name,
				currentEntityMatches[i].Second.Namespace
			});
			pickerEntity.DisplayText = string.Format(CultureInfo.CurrentCulture, SPResource.GetString("BusinessDataFieldEditor_EntityAndSystemFormatString_Text"), new object[2]
			{
				BdcClientUtil.GetLocalizedName(currentEntityMatches[i].Second),
				BdcClientUtil.GetLocalizedName(currentEntityMatches[i].First)
			});
			array[i] = pickerEntity;
		}
		return array;
	}
}
