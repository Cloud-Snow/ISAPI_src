using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This control is deprecated for Taxonomy Control")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[ValidationProperty("Values")]
public sealed class ChoiceEditor : EntityEditorWithPicker
{
	[StructLayout(LayoutKind.Sequential, Size = 1)]
	internal struct ChoiceColumn
	{
		public const string Value = "Value";
	}

	private bool m_ShowAdd = true;

	private bool m_AllowAdd = true;

	private Property m_Property;

	private Dictionary<string, PickerEntity[]> m_dictMoreMatches = new Dictionary<string, PickerEntity[]>(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));

	private Dictionary<string, bool> m_dictExactMatch = new Dictionary<string, bool>(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));

	public override string CheckItemToolTip => string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ChoiceListCheckValues), new object[1] { Property.DisplayName });

	public override string BrowseButtonToolTip => string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ChoiceListBrowseToolTip), new object[1] { Property.DisplayName });

	public Property Property
	{
		get
		{
			return m_Property;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.Exception_ChoicePicker_cs0));
			}
			m_Property = value;
			base.MultiSelect = value.IsMultivalued;
			base.EntitySeparators = Property.GetInputSeparators(value.Separator);
			base.Title = m_Property.DisplayName;
			if (m_Property.ChoiceType == ChoiceTypes.Off || m_Property.ChoiceType == ChoiceTypes.None)
			{
				base.ShowButtons = false;
			}
			if (m_Property.ChoiceType == ChoiceTypes.Open && FindControl("checkNames") is HyperLink hyperLink)
			{
				hyperLink.Style.Add("display", "none");
			}
			UpdateCustomProperty();
		}
	}

	public ReadOnlyCollection<object> Values => new ReadOnlyCollection<object>(GetResolvedEntityValues());

	public override string NoMatchesText => StringResourceManager.GetString(LocStringId.ChoiceListNoMatches);

	public override string MoreItemsText => StringResourceManager.GetString(LocStringId.ChoiceListMoreChoices);

	public bool ShowAdd
	{
		get
		{
			return m_ShowAdd;
		}
		set
		{
			m_ShowAdd = value;
		}
	}

	public bool AllowAdd
	{
		get
		{
			return m_AllowAdd;
		}
		set
		{
			m_AllowAdd = value;
		}
	}

	public void SetValues(object[] values)
	{
		UpdateEntities(GetMultivalueEntities(values));
	}

	private ArrayList GetMultivalueEntities(object[] multiValue)
	{
		int num = ((multiValue != null && multiValue.Length != 0) ? multiValue.Length : 0);
		List<PickerEntity> list = new List<PickerEntity>(num);
		for (int i = 0; i < num; i = checked(i + 1))
		{
			PickerEntity pickerEntity = new PickerEntity();
			pickerEntity.Key = (string)multiValue[i];
			pickerEntity.IsResolved = true;
			list.Add(ValidateEntity(pickerEntity));
		}
		return new ArrayList(list);
	}

	private string[] GetResolvedEntityValues()
	{
		ArrayList resolvedEntities = base.ResolvedEntities;
		List<string> list = new List<string>(resolvedEntities.Count);
		foreach (PickerEntity item in resolvedEntities)
		{
			list.Add(item.Key);
		}
		return list.ToArray();
	}

	private void UpdateCustomProperty()
	{
		base.CustomProperty = Property.Name;
	}

	private PickerEntity[] FindEntity(string key)
	{
		List<PickerEntity> list = new List<PickerEntity>();
		string[] array = m_Property.ChoiceList.FindTerms(key, ChoiceListSearchOption.StartsWith);
		string[] array2 = array;
		foreach (string text in array2)
		{
			PickerEntity pickerEntity = new PickerEntity();
			pickerEntity.Key = text;
			pickerEntity.DisplayText = text;
			pickerEntity.IsResolved = true;
			list.Add(pickerEntity);
		}
		return list.ToArray();
	}

	protected override PickerEntity[] ResolveErrorBySearch(string unresolvedText)
	{
		if (m_dictMoreMatches.ContainsKey(unresolvedText))
		{
			return m_dictMoreMatches[unresolvedText];
		}
		return null;
	}

	public ChoiceEditor()
	{
		base.PickerDialogType = typeof(ChoiceDialog);
		base.AllowTypeIn = true;
		base.ValidatorEnabled = true;
		base.Title = StringResourceManager.GetString(LocStringId.ChoiceEditorTitle);
		base.CheckButtonImageName = "/_layouts/images/checkvalues.gif";
		BrowseButtonImageName = "/_layouts/images/choicebrowse.gif";
		DialogTitle = StringResourceManager.GetString(LocStringId.ChoiceListDialogTitle);
	}

	public ChoiceEditor(Property property)
		: this()
	{
		Property = property;
	}

	public override PickerEntity ValidateEntity(PickerEntity entity)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (entity.IsResolved)
		{
			return entity;
		}
		if (m_Property.ChoiceType == ChoiceTypes.None || m_Property.ChoiceType == ChoiceTypes.Off)
		{
			try
			{
				UserProfileManager userProfileManager = new UserProfileManager();
				PropertyDataType propertyDataType = userProfileManager.PropertyDataTypes[m_Property.Type];
				if (propertyDataType.IsURL)
				{
					UserProfileGlobal.ValidatedUrl(entity.Key);
				}
				entity.DisplayText = entity.Key;
				entity.IsResolved = true;
			}
			catch (PropertyInvalidValueException)
			{
				entity.IsResolved = false;
				entity.Description = StringResourceManager.GetString(LocStringId.UserProfileEditor_Error_URLFormat_Text);
			}
			catch (PropertyInvalidFormatException)
			{
				entity.IsResolved = false;
				entity.Description = StringResourceManager.GetString(LocStringId.UserProfileEditor_Error_URLFormat_Text);
			}
		}
		else
		{
			PickerEntity[] array = FindEntity(entity.Key);
			if (array.Length == 1 && string.Compare(array[0].Key, entity.Key, StringComparison.OrdinalIgnoreCase) == 0)
			{
				entity = array[0];
			}
			else if (array.Length == 0)
			{
				entity.Description = StringResourceManager.GetString(LocStringId.ChoiceListEntryNotFound);
				if (m_Property.ChoiceType == ChoiceTypes.Open && AllowAdd)
				{
					entity.DisplayText = entity.Key;
					entity.IsResolved = true;
				}
			}
			else
			{
				if (m_Property.ChoiceType == ChoiceTypes.Open)
				{
					PickerEntity[] array2 = array;
					foreach (PickerEntity pickerEntity in array2)
					{
						if (string.Compare(pickerEntity.Key, entity.Key, StringComparison.OrdinalIgnoreCase) == 0)
						{
							m_dictExactMatch.Add(entity.Key, value: true);
							break;
						}
					}
					if (!m_dictExactMatch.ContainsKey(entity.Key))
					{
						List<PickerEntity> list = new List<PickerEntity>(checked(array.Length + 1));
						PickerEntity pickerEntity2 = new PickerEntity();
						pickerEntity2.Key = entity.Key;
						pickerEntity2.DisplayText = entity.DisplayText;
						pickerEntity2.IsResolved = true;
						list.Add(pickerEntity2);
						list.AddRange(array);
						array = list.ToArray();
					}
				}
				m_dictMoreMatches.Add(entity.Key, array);
				entity.Clear();
				if (PreferContentEditableDiv)
				{
					entity.Description = StringResourceManager.GetString(LocStringId.ChoiceListMoreResultsReturned);
				}
				else if (IsIE55Plus())
				{
					entity.Description = StringResourceManager.GetString(LocStringId.ChoiceListMoreResultsReturned);
				}
				else
				{
					entity.Description = StringResourceManager.GetString(LocStringId.ChoiceListMoreResultsReturnedDownLevel);
				}
			}
		}
		return entity;
	}
}
