using System;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebPartPages;

internal class SPDateTimeFieldRenderWorker : SPFieldRenderWorker
{
	public bool m_originalValue;

	public override string RenderField(SchemaFieldInfo fieldInfo, SPListNavigator navigator)
	{
		string empty = string.Empty;
		SPDateFormat sPDateFormat = SPDateFormat.ISO8601;
		object rowValue = navigator.GetRowValue(fieldInfo);
		if (rowValue == null)
		{
			return string.Empty;
		}
		SPFieldDateTime sPFieldDateTime = fieldInfo.spField as SPFieldDateTime;
		SPDateFormat sPDateFormat2 = ((sPFieldDateTime != null && sPFieldDateTime.DisplayFormat == SPDateTimeFieldFormatType.DateOnly) ? SPDateFormat.DateOnly : SPDateFormat.DateTime);
		string text = rowValue as string;
		switch (fieldInfo.virtualField)
		{
		case VirtualFieldType.DateOnly:
			sPDateFormat = SPDateFormat.DateOnly;
			break;
		case VirtualFieldType.TimeOnly:
			sPDateFormat = SPDateFormat.TimeOnly;
			break;
		case VirtualFieldType.ISO8601:
			sPDateFormat = SPDateFormat.ISO8601;
			break;
		case VirtualFieldType.MonthDayOnly:
			sPDateFormat = SPDateFormat.MonthDayOnly;
			break;
		case VirtualFieldType.MonthYearOnly:
			sPDateFormat = SPDateFormat.MonthYearOnly;
			break;
		case VirtualFieldType.LongDate:
			sPDateFormat = SPDateFormat.LongDate;
			break;
		case VirtualFieldType.FriendlyDisplay:
			if (SPRelativeDateTime.isFriendlyDateTimeEnabled(sPFieldDateTime))
			{
				m_originalValue = true;
				sPDateFormat = sPDateFormat2;
				break;
			}
			return string.Empty;
		default:
			if (text != null && !m_originalValue && !SPRelativeDateTime.isFriendlyDateTimeEnabled(sPFieldDateTime))
			{
				return text;
			}
			sPDateFormat = sPDateFormat2;
			break;
		}
		SPWeb web = navigator._listItems.List.Fields.Web;
		object dateTimeFromObject = SPFieldDateTime.GetDateTimeFromObject(web, m_originalValue ? SPDateFormat.ISO8601 : sPDateFormat2, rowValue, bToUtc: false);
		if (fieldInfo.virtualField == VirtualFieldType.FriendlyDisplay)
		{
			empty = SPRelativeDateTime.GetRelativeDateTimeJavaScriptString(web, DateTime.UtcNow, (DateTime)dateTimeFromObject, sPDateFormat == SPDateFormat.DateTime);
			if (sPFieldDateTime.InternalName == "Modified" || sPFieldDateTime.InternalName == "Created")
			{
				string[] array = empty.Split('|');
				if (array.Length >= 2 && array[0] != "0" && array[1] == "1")
				{
					empty = "1|0|1";
				}
			}
		}
		else
		{
			empty = SPUtility.FormatDateTime(sPDateFormat, (DateTime)dateTimeFromObject, web, text);
		}
		return empty;
	}
}
