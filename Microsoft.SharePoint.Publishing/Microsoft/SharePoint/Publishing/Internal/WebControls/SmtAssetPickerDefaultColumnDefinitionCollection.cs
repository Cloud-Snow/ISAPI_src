using System;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class SmtAssetPickerDefaultColumnDefinitionCollection : SmtColumnDefinitionCollection
{
	private bool preferImageColumns;

	private static readonly Guid[] DefaultDocumentDetailsFields = new Guid[4]
	{
		SPBuiltInFieldId.LinkFilename,
		SPBuiltInFieldId._ModerationStatus,
		SPBuiltInFieldId.Modified,
		SPBuiltInFieldId.Editor
	};

	private static readonly Guid[] DefaultImageDetailsFields = new Guid[5]
	{
		SPBuiltInFieldId.LinkFilename,
		SPBuiltInFieldId.ImageWidth,
		SPBuiltInFieldId.ImageHeight,
		SPBuiltInFieldId.FileSizeDisplay,
		SPBuiltInFieldId._ModerationStatus
	};

	public bool PreferImageColumn => preferImageColumns;

	internal SmtAssetPickerDefaultColumnDefinitionCollection(SPList list, bool shouldUseImageColumns)
	{
		preferImageColumns = shouldUseImageColumns;
		Initialize(list);
	}

	internal static bool CanSupportDocumentDetails(SPList list)
	{
		if (list.BaseType == SPBaseType.DocumentLibrary && ListContainsFieldId(list, SPBuiltInFieldId.DocIcon) && ListContainsFieldId(list, SPBuiltInFieldId.LinkFilename) && ListContainsFieldId(list, SPBuiltInFieldId.Modified))
		{
			return ListContainsFieldId(list, SPBuiltInFieldId.Editor);
		}
		return false;
	}

	internal static bool CanSupportImageDetails(SPList list)
	{
		if (list.BaseType == SPBaseType.DocumentLibrary && ListContainsFieldId(list, SPBuiltInFieldId.DocIcon) && ListContainsFieldId(list, SPBuiltInFieldId.LinkFilename))
		{
			return ListContainsFieldId(list, SPBuiltInFieldId.FileSizeDisplay);
		}
		return false;
	}

	private static bool ListContainsFieldId(SPList list, Guid fieldId)
	{
		return null != ListGetFieldSafe(list, fieldId);
	}

	private static SPField ListGetFieldSafe(SPList list, Guid fieldId)
	{
		try
		{
			return list.Fields[fieldId];
		}
		catch (ArgumentException)
		{
			return null;
		}
	}

	private void Initialize(SPList list)
	{
		checked
		{
			int num = base.MandatoryColumnCount - 1;
			bool flag = false;
			if (list.BaseType == SPBaseType.DocumentLibrary)
			{
				string key = Resources.GetString("SmtOLContainerTypeName");
				base.InternalNames.Add(key, "TypeImage");
				base.FldTypes.Add(key, SPFieldType.Text);
				base.Filterable.Add(key, value: true);
				base.Sortable.Add(key, value: true);
				flag = true;
				num++;
			}
			Guid[] array = DefaultDocumentDetailsFields;
			if (PreferImageColumn && CanSupportImageDetails(list))
			{
				array = DefaultImageDetailsFields;
			}
			Guid[] array2 = array;
			foreach (Guid guid in array2)
			{
				if (flag && !(SPBuiltInFieldId.DocIcon != guid))
				{
					continue;
				}
				SPField sPField = ListGetFieldSafe(list, guid);
				if (AddFieldAsColumn(sPField))
				{
					num++;
					if (SPBuiltInFieldId.LinkFilename == guid && string.IsNullOrEmpty(base.MenuColumn))
					{
						base.MenuColumn = sPField.Title;
						base.MenuColumnNumber = num;
					}
				}
			}
		}
	}
}
