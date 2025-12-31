using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy;

/// <summary>A collection of TaxonomyFieldValue objects.</summary>
[ClientCallableType(ServerTypeId = "C3DFAE10-F3BF-4894-9012-BB60665B6D91", CollectionChildItemType = typeof(TaxonomyFieldValue), ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class TaxonomyFieldValueCollection : List<TaxonomyFieldValue>
{
	private SPField field;

	private TaxonomyFieldValueCollection()
	{
	}

	/// <param name="fieldValue"></param>
	/// <param name="creatingField"></param>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public TaxonomyFieldValueCollection(string fieldValue, SPField creatingField)
	{
		field = creatingField;
		InitializeWithFieldValue(fieldValue);
	}

	/// <param name="creatingField"></param>
	public TaxonomyFieldValueCollection(SPField creatingField)
	{
		field = creatingField;
	}

	/// <param name="fieldValue"></param>
	public TaxonomyFieldValueCollection(string fieldValue)
	{
		InitializeWithFieldValue(fieldValue);
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		StringBuilder stringBuilder = new StringBuilder();
		bool flag = true;
		using (Enumerator enumerator = GetEnumerator())
		{
			while (enumerator.MoveNext())
			{
				TaxonomyFieldValue current = enumerator.Current;
				if (current != null)
				{
					if (flag)
					{
						flag = false;
					}
					else
					{
						stringBuilder.Append(';');
					}
					stringBuilder.Append(current.ToString());
				}
			}
		}
		return stringBuilder.ToString();
	}

	internal bool ContainsGuid(string guid)
	{
		bool result = false;
		using (Enumerator enumerator = GetEnumerator())
		{
			while (enumerator.MoveNext())
			{
				TaxonomyFieldValue current = enumerator.Current;
				if (string.Compare(guid, current.TermGuid, StringComparison.OrdinalIgnoreCase) == 0)
				{
					result = true;
					break;
				}
			}
		}
		return result;
	}

	/// <param name="text"></param>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public void PopulateFromLabelGuidPairs(string text)
	{
		if (!string.IsNullOrEmpty(text))
		{
			string[] array = text.Split(';');
			string[] array2 = array;
			foreach (string text2 in array2)
			{
				TaxonomyFieldValue taxonomyFieldValue = new TaxonomyFieldValue(field, throwException: false);
				taxonomyFieldValue.PopulateFromLabelGuidPair(text2);
				Add(taxonomyFieldValue);
			}
		}
	}

	private void InitializeWithFieldValue(string fieldValue)
	{
		if (!string.IsNullOrEmpty(fieldValue))
		{
			string[] array = fieldValue.Split(new string[1] { SPFieldMultiColumnValue.Delimiter }, StringSplitOptions.None);
			if (array.Length % 2 != 0)
			{
				throw new SPFieldValidationException(Resources.GetString("ErrorValueNotFormatted"));
			}
			checked
			{
				for (int i = 0; i < array.Length; i += 2)
				{
					TaxonomyFieldValue item = ((field == null) ? new TaxonomyFieldValue(array[i] + SPFieldMultiColumnValue.Delimiter + array[i + 1]) : new TaxonomyFieldValue(array[i] + SPFieldMultiColumnValue.Delimiter + array[i + 1], field));
					Add(item);
				}
			}
		}
	}
}
