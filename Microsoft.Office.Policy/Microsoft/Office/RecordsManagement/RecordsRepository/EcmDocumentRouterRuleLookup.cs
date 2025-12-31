using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.SharePoint;

namespace Microsoft.Office.RecordsManagement.RecordsRepository;

internal class EcmDocumentRouterRuleLookup : EcmDocumentRouterRuleComparableType
{
	protected bool IsMultiValueField;

	internal override SupportedOperators SupportedOperators => (SupportedOperators)65;

	internal EcmDocumentRouterRuleLookup()
	{
	}

	internal EcmDocumentRouterRuleLookup(bool isMultiValueField)
	{
		IsMultiValueField = isMultiValueField;
	}

	public override bool? IsEqual(object columnValue, object specifiedValue)
	{
		if (specifiedValue == null)
		{
			return true;
		}
		if (columnValue == null)
		{
			return false;
		}
		if (IsMultiValueField)
		{
			Dictionary<string, string> multiValueLookUps = GetMultiValueLookUps(columnValue);
			Dictionary<string, string> multiValueLookUps2 = GetMultiValueLookUps(specifiedValue);
			if (multiValueLookUps.Count != multiValueLookUps2.Count)
			{
				return false;
			}
			foreach (string key in multiValueLookUps2.Keys)
			{
				if (!multiValueLookUps.ContainsKey(key) && !multiValueLookUps.ContainsValue(multiValueLookUps2[key]))
				{
					return false;
				}
			}
			return true;
		}
		GetLookupValues(specifiedValue, out var lookupInt, out var lookupName, out var matchValuesOnly);
		GetLookupValues(columnValue, out var lookupInt2, out var lookupName2, out var matchValuesOnly2);
		return (!matchValuesOnly && !matchValuesOnly2 && string.Compare(lookupInt, lookupInt2, StringComparison.OrdinalIgnoreCase) == 0) || string.Compare(lookupName, lookupName2, StringComparison.OrdinalIgnoreCase) == 0;
	}

	private static void GetLookupValues(object lookupObject, out string lookupInt, out string lookupName, out bool matchValuesOnly)
	{
		lookupInt = "-1";
		lookupName = string.Empty;
		matchValuesOnly = true;
		if (lookupObject != null)
		{
			SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue(lookupObject.ToString());
			lookupInt = sPFieldLookupValue.LookupId.ToString(NumberFormatInfo.InvariantInfo);
			lookupName = sPFieldLookupValue.LookupValue;
			matchValuesOnly = sPFieldLookupValue.LookupId == -1;
		}
	}

	private static Dictionary<string, string> GetMultiValueLookUps(object lookupObject)
	{
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		SPFieldMultiColumnValue sPFieldMultiColumnValue = new SPFieldMultiColumnValue(lookupObject.ToString());
		if (sPFieldMultiColumnValue.Count > 0)
		{
			int num = 0;
			for (num = 0; num < sPFieldMultiColumnValue.Count - 1; num += 2)
			{
				dictionary.Add(sPFieldMultiColumnValue[num], sPFieldMultiColumnValue[num + 1]);
			}
			if (num < sPFieldMultiColumnValue.Count)
			{
				dictionary.Add(sPFieldMultiColumnValue[num], string.Empty);
			}
		}
		return dictionary;
	}
}
