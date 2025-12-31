using System;
using System.Collections;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Text;
using System.Web;
using System.Xml;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Workflow;

internal class BulkWrkTaskUtil
{
	private const uint uMaxItemsPerQuery = 1000u;

	private static char[] s_rgstrCommaSplit = new char[1] { ',' };

	private static char[] s_rgstrEqualSplit = new char[1] { '=' };

	private static char[] s_rgstrAndSplit = new char[1] { '&' };

	private static char[] s_rgstrSlashSplit = new char[1] { '/' };

	private static char s_chQMark = '?';

	private BulkWrkTaskUtil()
	{
	}

	internal static SPListItemCollection GetListItems(NameValueCollection queryString, SPWeb web, ref SPListItemCollectionPosition pos, ref ArrayList filtersList, DateTime createdTime)
	{
		Guid uniqueID = new Guid(SPHttpUtility.UrlKeyValueDecode(queryString["List"]));
		Guid guid = new Guid(SPHttpUtility.UrlKeyValueDecode(queryString["View"]));
		SPList sPList = web.Lists[uniqueID];
		SPView view = sPList.Views[guid];
		SPQuery sPQuery = new SPQuery();
		NameValueCollection fieldsAndValues = ParseFilterParams(queryString["Source"]);
		string query = BuildSPQuery(GetBaseQueryFromView(view), fieldsAndValues, sPList.Fields, sPList.ContentTypes, ref filtersList, createdTime);
		sPQuery.Query = query;
		sPQuery.RowLimit = 1000u;
		sPQuery.ListItemCollectionPosition = pos;
		SPListItemCollection items = sPList.GetItems(sPQuery);
		pos = items.ListItemCollectionPosition;
		return items;
	}

	internal static SPListItemCollection GetListItems(NameValueCollection queryString, SPWeb web, ref SPListItemCollectionPosition pos)
	{
		ArrayList filtersList = null;
		return GetListItems(queryString, web, ref pos, ref filtersList);
	}

	internal static SPListItemCollection GetListItems(NameValueCollection queryString, SPWeb web, ref SPListItemCollectionPosition pos, ref ArrayList filtersList)
	{
		return GetListItems(queryString, web, ref pos, ref filtersList, DateTime.UtcNow);
	}

	private static NameValueCollection ParseFilterParams(string strFilterParams)
	{
		int num = strFilterParams.IndexOf('#');
		if (num != -1)
		{
			strFilterParams = strFilterParams.Substring(0, num);
		}
		strFilterParams = SPHttpUtility.UrlPathDecode(strFilterParams, allowHashParameter: false);
		NameValueCollection nameValueCollection = new NameValueCollection(StringComparer.Ordinal);
		int num2 = strFilterParams.IndexOf(s_chQMark);
		if (num2 == -1)
		{
			return nameValueCollection;
		}
		strFilterParams = strFilterParams.Substring(num2 + 1);
		string[] array = strFilterParams.Split(s_rgstrAndSplit, StringSplitOptions.RemoveEmptyEntries);
		string[] array2 = array;
		foreach (string text in array2)
		{
			string[] array3 = text.Split(s_rgstrEqualSplit, StringSplitOptions.None);
			if (array3.Length == 2)
			{
				nameValueCollection.Add(array3[0], array3[1]);
			}
		}
		return nameValueCollection;
	}

	private static string BuildSPQuery(string strViewQuery, NameValueCollection fieldsAndValues, SPFieldCollection taskFields, SPContentTypeCollection ctcol, ref ArrayList filtersList, DateTime createdTime)
	{
		StringBuilder stringBuilder = new StringBuilder();
		int num = 0;
		StringBuilder stringBuilder2 = IncludeInitialWFContentTypesToQuery(ctcol);
		if (!string.IsNullOrEmpty(strViewQuery))
		{
			num++;
			stringBuilder2.Append(strViewQuery);
		}
		stringBuilder2.Append("<Leq>");
		stringBuilder2.Append("<FieldRef Name=\"Created\"/>");
		stringBuilder2.Append("<Value Type=\"DateTime\" IncludeTimeValue=\"TRUE\" StorageTZ=\"TRUE\">");
		stringBuilder2.Append(SPUtility.CreateISO8601DateTimeFromSystemDateTime(createdTime));
		stringBuilder2.Append("</Value>");
		stringBuilder2.Append("</Leq>");
		string text = "FilterField";
		string text2 = "FilterValue";
		int num2 = 1;
		while (true)
		{
			string text3 = fieldsAndValues.Get(text + num2);
			string text4 = fieldsAndValues.Get(text2 + num2);
			if (text3 == null || text4 == null)
			{
				break;
			}
			string text5 = SPHttpUtility.UrlKeyValueDecode(text3.Split(s_rgstrCommaSplit)[0]);
			string strValue = SPHttpUtility.UrlKeyValueDecode(text4.Split(s_rgstrCommaSplit)[0]);
			SPField sPField = null;
			try
			{
				sPField = taskFields.GetFieldByInternalName(text5);
			}
			catch (ArgumentException)
			{
				throw new SPException((string)HttpContext.GetGlobalResourceObject("dlc", "BulkWrkTaskHandler_NoBulkActionableTasks", CultureInfo.CurrentUICulture));
			}
			string typeAsString = sPField.TypeAsString;
			if (++num > 1)
			{
				stringBuilder2.Append("</And>");
			}
			string text6 = SPHttpUtility.HtmlEncode(text5);
			string text7 = SPHttpUtility.HtmlEncode(GetActualValue(strValue, sPField.Type));
			if (string.IsNullOrEmpty(text7))
			{
				stringBuilder2.Append(string.Format(CultureInfo.InvariantCulture, "<IsNull><FieldRef Name=\"{0}\"></FieldRef></IsNull></And>", new object[1] { text6 }));
			}
			else
			{
				stringBuilder2.Append(string.Format(CultureInfo.InvariantCulture, "<Eq><FieldRef Name=\"{0}\"></FieldRef><Value Type=\"{1}\">{2}</Value></Eq></And>", new object[3] { text6, typeAsString, text7 }));
			}
			if (filtersList != null)
			{
				filtersList.Add(new FilterField(sPField.Title, strValue, typeAsString));
			}
			num2++;
		}
		stringBuilder.Append("<Where>");
		for (int i = 0; i < num; i++)
		{
			stringBuilder.Append("<And>");
		}
		stringBuilder.Append(stringBuilder2.ToString());
		if (num > 0)
		{
			stringBuilder.Append("</And>");
		}
		stringBuilder.Append("</Where>");
		return stringBuilder.ToString();
	}

	private static StringBuilder IncludeInitialWFContentTypesToQuery(SPContentTypeCollection ctcol)
	{
		StringBuilder stringBuilder = new StringBuilder();
		StringBuilder stringBuilder2 = new StringBuilder();
		int num = 0;
		foreach (SPContentType item in ctcol)
		{
			if (item.Id.IsChildOf(SPBuiltInContentTypeId.WorkflowTask))
			{
				num++;
				stringBuilder.Append("<Eq><FieldRef Name=\"ContentTypeId\"></FieldRef>");
				stringBuilder.Append("<Value Type=\"ContentTypeId\">");
				stringBuilder.Append(item.Id);
				stringBuilder.Append("</Value></Eq>");
				if (num >= 2)
				{
					stringBuilder2.Append("<Or>");
					stringBuilder.Append("</Or>");
				}
			}
		}
		return stringBuilder2.Append(stringBuilder.ToString());
	}

	private static string GetActualValue(string strValue, SPFieldType spType)
	{
		string result = strValue;
		if (string.IsNullOrEmpty(strValue))
		{
			return result;
		}
		if (spType == SPFieldType.DateTime)
		{
			try
			{
				string[] array = strValue.Split(s_rgstrSlashSplit);
				result = array[2] + "-" + St2Digits(array[0]) + "-" + St2Digits(array[1]) + "T00:00:00Z";
			}
			catch (ArgumentException)
			{
				result = strValue;
			}
		}
		return result;
	}

	private static string St2Digits(string strValue)
	{
		if (int.Parse(strValue, CultureInfo.InvariantCulture) < 10 && !strValue.StartsWith("0", StringComparison.Ordinal))
		{
			strValue = "0" + strValue;
		}
		return strValue;
	}

	private static string GetBaseQueryFromView(SPView view)
	{
		string result = string.Empty;
		try
		{
			using StringReader input = new StringReader("<root>" + view.Query + "</root>");
			XmlTextReader xmlTextReader = new XmlTextReader(input);
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlTextReader.Read();
			while (xmlTextReader.Read())
			{
				if (xmlTextReader.Name.ToUpper(CultureInfo.InvariantCulture) == "WHERE")
				{
					result = xmlTextReader.ReadInnerXml();
					break;
				}
			}
		}
		catch (XmlException)
		{
			result = string.Empty;
		}
		return result;
	}
}
