using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization.Formatters.Binary;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.ApplicationRegistry.Infrastructure;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.Office.Server.Security;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class EntityPicker : EntityEditorWithPicker
{
	private const uint MatchUpperBound = 10u;

	private IList<Pair<LobSystemInstance, Entity>> currentEntityMatches = new List<Pair<LobSystemInstance, Entity>>();

	private BdcAccessor bdcAccessor = new BdcAccessor();

	public override string CheckItemToolTip => StringResourceManager.GetString(LocStringId.BusinessDataEntityPicker_ResolveButtonToolTip);

	public override string MoreItemsText => StringResourceManager.GetString(LocStringId.BusinessDataEntityPicker_DisambiguationPopup_MoreItems);

	public override string NoMatchesText => StringResourceManager.GetString(LocStringId.BusinessDataEntityPicker_DisambiguationPopup_NoMatchingItems);

	public Pair<LobSystemInstance, Entity> PickedValue
	{
		get
		{
			if (base.ResolvedEntities != null && base.ResolvedEntities.Count > 0)
			{
				string key = ((PickerEntity)base.ResolvedEntities[0]).Key;
				string[] array = key.Split(' ');
				uint metadataObjectId = Convert.ToUInt32(array[1], CultureInfo.InvariantCulture);
				uint metadataObjectId2 = Convert.ToUInt32(array[0], CultureInfo.InvariantCulture);
				return new Pair<LobSystemInstance, Entity>(LobSystemInstance.GetById(metadataObjectId2), Entity.GetById(metadataObjectId));
			}
			return default(Pair<LobSystemInstance, Entity>);
		}
		set
		{
			if (value.IsEmpty)
			{
				throw new ArgumentException("value");
			}
			PickerEntity pickerEntity = new PickerEntity();
			pickerEntity.Key = value.First.Id + " " + value.Second.Id;
			pickerEntity.DisplayText = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BusinessDataFieldEditor_EntityAndSystemFormatString_Text), new object[2]
			{
				BdcClientUtil.GetLocalizedName(value.Second),
				BdcClientUtil.GetLocalizedName(value.First)
			});
			pickerEntity.IsResolved = true;
			ArrayList arrayList = new ArrayList();
			arrayList.Add(pickerEntity);
			UpdateEntities(arrayList);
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
			if (!Microsoft.Office.Server.Security.SafeSerialization.IsSafeBinaryFormatterStreamWithAllowList(serializationStream, allowList))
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

	public EntityPicker()
	{
		char[] entitySeparators = new char[1];
		base.EntitySeparators = entitySeparators;
		base.PickerDialogType = typeof(EntityPickerDialog);
		EntityPickerExtendedData = new EntityPickerExtendedData();
		DialogImage = "/" + SPUtility.ContextLayoutsFolder + "/images/bizpicker.gif";
		base.Title = StringResourceManager.GetString(LocStringId.BusinessDataEntityPicker_PickerTextBoxToolTip);
		DialogTitle = StringResourceManager.GetString(LocStringId.BusinessDataEntityPicker_PickerDialogTitle);
		base.ShowEntityDisplayTextInTextBox = true;
	}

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

	public override PickerEntity ValidateEntity(PickerEntity pickerEntityNeedingValidation)
	{
		if (!pickerEntityNeedingValidation.IsResolved)
		{
			if (!string.IsNullOrEmpty(pickerEntityNeedingValidation.Key) && pickerEntityNeedingValidation.Key.Equals(pickerEntityNeedingValidation.DisplayText))
			{
				try
				{
					string[] array = pickerEntityNeedingValidation.Key.Split(' ');
					if (array.Length == 2)
					{
						uint metadataObjectId = Convert.ToUInt32(array[1], CultureInfo.InvariantCulture);
						uint metadataObjectId2 = Convert.ToUInt32(array[0], CultureInfo.InvariantCulture);
						pickerEntityNeedingValidation.DisplayText = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BusinessDataFieldEditor_EntityAndSystemFormatString_Text), new object[2]
						{
							BdcClientUtil.GetLocalizedName(Entity.GetById(metadataObjectId)),
							BdcClientUtil.GetLocalizedName(LobSystemInstance.GetById(metadataObjectId2))
						});
						pickerEntityNeedingValidation.IsResolved = true;
						return pickerEntityNeedingValidation;
					}
				}
				catch
				{
				}
			}
			currentEntityMatches = bdcAccessor.FindMatching(pickerEntityNeedingValidation.DisplayText);
			if (currentEntityMatches.Count > 1)
			{
				pickerEntityNeedingValidation.Description = StringResourceManager.GetString(LocStringId.BusinessDataEntityPicker_MultipleMatches_HoverOverRedUnderlinesText);
			}
			else if (currentEntityMatches.Count == 0)
			{
				pickerEntityNeedingValidation.Description = StringResourceManager.GetString(LocStringId.BusinessDataEntityPicker_NoMatches_HoverOverRedUnderlinedText);
			}
			else if (currentEntityMatches.Count == 1)
			{
				pickerEntityNeedingValidation.IsResolved = true;
				pickerEntityNeedingValidation.Key = currentEntityMatches[0].First.Id + " " + currentEntityMatches[0].Second.Id;
				pickerEntityNeedingValidation.DisplayText = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BusinessDataFieldEditor_EntityAndSystemFormatString_Text), new object[2]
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
		for (int i = 0; i < array.Length; i = checked(i + 1))
		{
			PickerEntity pickerEntity = new PickerEntity();
			pickerEntity.IsResolved = true;
			pickerEntity.Key = currentEntityMatches[i].First.Id + " " + currentEntityMatches[i].Second.Id;
			pickerEntity.DisplayText = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BusinessDataFieldEditor_EntityAndSystemFormatString_Text), new object[2]
			{
				BdcClientUtil.GetLocalizedName(currentEntityMatches[i].Second),
				BdcClientUtil.GetLocalizedName(currentEntityMatches[i].First)
			});
			array[i] = pickerEntity;
		}
		return array;
	}
}
