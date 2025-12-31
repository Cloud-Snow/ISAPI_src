using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Text;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Utilities;

internal sealed class FieldIndexDictionary : KeyedCollection<string, FieldIndexRef>
{
	private const string IndexSeparator = "; ";

	protected override string GetKeyForItem(FieldIndexRef item)
	{
		if (item == null)
		{
			return string.Empty;
		}
		return item.FieldIndexKey;
	}

	public void AddIfKeyNotContained(FieldIndexRef item)
	{
		KeyedCollectionHelper.AddIfKeyNotContained(GetKeyForItem(item), item, this);
	}

	public override string ToString()
	{
		bool flag = true;
		StringBuilder stringBuilder = new StringBuilder();
		using (IEnumerator<FieldIndexRef> enumerator = GetEnumerator())
		{
			while (enumerator.MoveNext())
			{
				FieldIndexRef current = enumerator.Current;
				stringBuilder.Append(current.ToString());
				if (flag)
				{
					flag = false;
				}
				else
				{
					stringBuilder.Append("; ");
				}
			}
		}
		return stringBuilder.ToString();
	}

	internal static bool IsMultiValueLookupField(SPField field)
	{
		if (field is SPFieldLookup sPFieldLookup)
		{
			return sPFieldLookup.AllowMultipleValues;
		}
		return false;
	}

	internal static FieldIndexDictionary GetAvailableIndicesForList(SPList sourceList)
	{
		return GetAvailableIndicesForList(sourceList, includeMultiValueLookup: true);
	}

	internal static FieldIndexDictionary GetAvailableIndicesForList(SPList sourceList, bool includeMultiValueLookup)
	{
		CommonUtility.ConfirmNotNull(sourceList, "sourceList");
		FieldIndexDictionary fieldIndexDictionary = new FieldIndexDictionary();
		foreach (SPFieldIndex fieldIndex in sourceList.FieldIndexes)
		{
			if (fieldIndex.FieldCount == 2)
			{
				SPField sPField = CommonUtility.TryGetField(sourceList.Fields, fieldIndex.GetField(0));
				SPField sPField2 = CommonUtility.TryGetField(sourceList.Fields, fieldIndex.GetField(1));
				if (sPField != null && sPField2 != null)
				{
					FieldIndexRef item = new FieldIndexRef(fieldIndex.Id, sPField.InternalName, sPField.Id, sPField.Type, sPField2.InternalName, sPField2.Id, sPField2.Type);
					fieldIndexDictionary.AddIfKeyNotContained(item);
				}
			}
		}
		foreach (SPField field in sourceList.Fields)
		{
			if (field.Indexed)
			{
				FieldIndexRef item2 = new FieldIndexRef(field.Id, field.InternalName, field.Id, field.Type, indexedMVLField: false);
				fieldIndexDictionary.AddIfKeyNotContained(item2);
			}
			else if (includeMultiValueLookup && IsMultiValueLookupField(field))
			{
				FieldIndexRef item3 = new FieldIndexRef(field.Id, field.InternalName, field.Id, field.Type, indexedMVLField: true);
				fieldIndexDictionary.AddIfKeyNotContained(item3);
			}
		}
		return fieldIndexDictionary;
	}
}
