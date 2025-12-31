using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebPartPages;

internal class SPUrlEncodeFieldRenderWorker : SPFieldRenderWorker
{
	public override string RenderField(SchemaFieldInfo fieldInfo, SPListNavigator navigator)
	{
		List<string> list = new List<string>();
		if (fieldInfo.fieldIndex2 >= 0)
		{
			list.Add(Convert.ToString(navigator.GetRowValue(fieldInfo.fieldIndex2), CultureInfo.InvariantCulture));
		}
		string text = base.RenderField(fieldInfo, navigator);
		if (fieldInfo.spField.IsDateTimeField)
		{
			int num = text.IndexOf('T');
			if (num > 0)
			{
				text = text.Substring(0, num);
			}
			text = text.Replace("-", "");
		}
		else if (fieldInfo.bMayContainLookupId && fieldInfo.spField != null && (fieldInfo.spField.Type == SPFieldType.Lookup || fieldInfo.spField is SPFieldLookup))
		{
			int num2 = text.IndexOf(";#", StringComparison.Ordinal);
			if (num2 > 0 && num2 < text.Length - 2)
			{
				text = text.Substring(num2 + 2);
			}
		}
		list.Add(text);
		return SPEncode.UrlEncode(SPUtility.ConvertMultiColumnValueToString(list, bAddLeadingTailingDelimiter: true, bPreserveEmpty: true));
	}
}
