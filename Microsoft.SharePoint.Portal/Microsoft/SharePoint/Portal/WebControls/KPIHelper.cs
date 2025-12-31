using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Security.Authentication;
using System.Text;
using System.Web;
using System.Web.Services.Protocols;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using Microsoft.AnalysisServices.AdomdClient;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.Office.Excel.Server.WebServices;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

internal static class KPIHelper
{
	private const string HttpContextWebsToCloseKeyName = "KpiWebsToClose";

	private static Dictionary<string, Guid> urlToListId = new Dictionary<string, Guid>();

	internal static DropDownList CreateFilterOption()
	{
		DropDownList dropDownList = new DropDownList();
		dropDownList.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.SiteAdminCreateSharePointKPI_ListFilterIsEqualTo_Option_Text), "IsEqualTo"));
		dropDownList.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.SiteAdminCreateSharePointKPI_ListFilterIsNotEqualTo_Option_Text), "IsNotEqualTo"));
		dropDownList.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.SiteAdminCreateSharePointKPI_ListFilterIsGreaterThan_Option_Text), "GreaterThan"));
		dropDownList.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.SiteAdminCreateSharePointKPI_ListFilterIsLessThan_Option_Text), "LessThan"));
		dropDownList.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.SiteAdminCreateSharePointKPI_ListFilterIsGreaterThanOrEqualTo_Option_Text), "GreaterThanOrEqualTo"));
		dropDownList.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.SiteAdminCreateSharePointKPI_ListFilterIsLessThanOrEqualTo_Option_Text), "LessThanOrEqualTo"));
		dropDownList.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.SiteAdminCreateSharePointKPI_ListFilterBeginsWith_Option_Text), "BeginsWith"));
		dropDownList.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.SiteAdminCreateSharePointKPI_ListFilterContains_Option_Text), "Contains"));
		return dropDownList;
	}

	internal static int OptionDropDownIndex(string optionValue)
	{
		return optionValue switch
		{
			"Eq" => 0, 
			"Neq" => 1, 
			"Gt" => 2, 
			"Lt" => 3, 
			"Geq" => 4, 
			"Leq" => 5, 
			"BeginsWith" => 6, 
			"Contains" => 7, 
			_ => 0, 
		};
	}

	internal static TableCell CreateIndentCell(int level)
	{
		TableCell tableCell = new TableCell();
		tableCell.CssClass = "ms-formspacer";
		Image image = new Image();
		image.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "trans.gif");
		image.Width = new Unit(checked(15 * level));
		image.GenerateEmptyAlternateText = true;
		tableCell.Controls.Add(image);
		return tableCell;
	}

	internal static Hashtable GetDropDownHashTable(DropDownList dropdownlist)
	{
		Hashtable hashtable = new Hashtable();
		for (int i = 0; i < dropdownlist.Items.Count; i = checked(i + 1))
		{
			string text = dropdownlist.Items[i].Value;
			if (text.LastIndexOf(":") > 0)
			{
				text = text.Remove(text.LastIndexOf(":"));
			}
			hashtable.Add(text, i);
		}
		return hashtable;
	}

	internal static string BuildOneItem(string fieldNameAndType, string fieldValue, string filterOption)
	{
		string text = (string.IsNullOrEmpty(fieldValue) ? string.Empty : fieldValue);
		string text2 = HttpEncodingUtility.HtmlAttributeEncode(FilterOptionTag(filterOption));
		string text3 = HttpEncodingUtility.HtmlAttributeEncode(fieldNameAndType.Substring(0, fieldNameAndType.LastIndexOf(':')));
		checked
		{
			string text4 = HttpEncodingUtility.HtmlAttributeEncode(fieldNameAndType.Substring(fieldNameAndType.LastIndexOf(':') + 1));
			if (text.StartsWith("[") && text.EndsWith("]"))
			{
				string strA = text.Substring(1, text.Length - 2);
				if (string.Compare(strA, StringResourceManager.GetString(LocStringId.SiteAdminCreateSharePointKPI_Today_Text), StringComparison.OrdinalIgnoreCase) == 0)
				{
					text = "<Today/>";
				}
				else if (string.Compare(strA, StringResourceManager.GetString(LocStringId.SiteAdminCreateSharePointKPI_Me_Text), StringComparison.OrdinalIgnoreCase) == 0)
				{
					text4 = "Integer";
					text = "<UserID Type=\"Integer\"/>";
				}
			}
			else if (fieldNameAndType.EndsWith(":Boolean"))
			{
				text = ((string.Compare(text, StringResourceManager.GetString(LocStringId.SiteAdminCreateSharePointKPI_Yes_Text), StringComparison.OrdinalIgnoreCase) != 0) ? "0" : "1");
			}
			else
			{
				switch (text4)
				{
				case "Number":
				case "Currency":
				case "Counter":
				case "PercentageNumber":
				{
					NumberStyles style = NumberStyles.Number;
					if (text4 == "Currency")
					{
						style = NumberStyles.Currency;
					}
					if (double.TryParse(text, style, CultureInfo.CurrentCulture, out var result2))
					{
						text = result2.ToString(CultureInfo.InvariantCulture);
					}
					else
					{
						text2 = "IsNull";
					}
					break;
				}
				case "DateTime":
					if (text.CompareTo("<Today/>") != 0)
					{
						if (DateTime.TryParse(text, out var result))
						{
							text = SPUtility.CreateISO8601DateTimeFromSystemDateTime(result);
						}
						break;
					}
					goto default;
				default:
					text = SPHttpUtility.HtmlEncode(text);
					break;
				}
			}
			string empty = string.Empty;
			if (text2 == "IsNull")
			{
				return "<" + text2 + "><FieldRef Name=\"" + text3 + "\"/></" + text2 + ">";
			}
			return "<" + text2 + "><FieldRef Name=\"" + text3 + "\"/><Value Type=\"" + text4 + "\">" + text + "</Value></" + text2 + ">";
		}
	}

	internal static string CombineItems(string query1, string query2, string AndOr)
	{
		return "<" + AndOr + ">" + query1 + query2 + "</" + AndOr + ">";
	}

	internal static void ParseQuery(string Query, out Stack queryAndOr, out ArrayList queryField, out ArrayList queryOperator, out ArrayList queryValue)
	{
		queryAndOr = new Stack();
		queryField = new ArrayList();
		queryValue = new ArrayList();
		queryOperator = new ArrayList();
		XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(Query));
		xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
		while (xmlTextReader.Read())
		{
			if (xmlTextReader.NodeType != XmlNodeType.Element)
			{
				continue;
			}
			if (xmlTextReader.Name == "And" || xmlTextReader.Name == "Or")
			{
				queryAndOr.Push(xmlTextReader.Name);
			}
			else if (xmlTextReader.Name == "FieldRef")
			{
				queryField.Add(xmlTextReader.GetAttribute("Name"));
			}
			else if (xmlTextReader.Name == "Value")
			{
				string strA = xmlTextReader["Type"];
				if (!xmlTextReader.Read())
				{
					continue;
				}
				if (xmlTextReader.NodeType == XmlNodeType.Text)
				{
					if (string.Compare(strA, "Boolean", StringComparison.OrdinalIgnoreCase) == 0)
					{
						if (xmlTextReader.Value.Trim() == "1")
						{
							queryValue.Add(StringResourceManager.GetString(LocStringId.SiteAdminCreateSharePointKPI_Yes_Text));
						}
						else if (xmlTextReader.Value.Trim() == "0")
						{
							queryValue.Add(StringResourceManager.GetString(LocStringId.SiteAdminCreateSharePointKPI_No_Text));
						}
						else
						{
							queryValue.Add(xmlTextReader.Value.Trim());
						}
					}
					else if (string.Compare(strA, "DateTime", StringComparison.OrdinalIgnoreCase) == 0)
					{
						string text = xmlTextReader.Value;
						if (!DateTime.TryParse(text, out var _))
						{
							continue;
						}
						try
						{
							text = SPUtility.CreateDateTimeFromISO8601DateTimeString(text).ToShortDateString();
						}
						catch (FormatException)
						{
						}
						finally
						{
							queryValue.Add(text);
						}
					}
					else
					{
						queryValue.Add(xmlTextReader.Value);
					}
				}
				else if (xmlTextReader.NodeType == XmlNodeType.Element)
				{
					if (xmlTextReader.Name == "Today")
					{
						queryValue.Add("[" + StringResourceManager.GetString(LocStringId.SiteAdminCreateSharePointKPI_Today_Text) + "]");
					}
					else if (xmlTextReader.Name == "UserID")
					{
						queryValue.Add("[" + StringResourceManager.GetString(LocStringId.SiteAdminCreateSharePointKPI_Me_Text) + "]");
					}
				}
				else
				{
					queryValue.Add(string.Empty);
				}
			}
			else if (!(xmlTextReader.Name == "Where"))
			{
				queryOperator.Add(xmlTextReader.Name);
			}
		}
	}

	internal static string FilterOptionTag(string filterOption)
	{
		return filterOption switch
		{
			"IsEqualTo" => "Eq", 
			"IsNotEqualTo" => "Neq", 
			"GreaterThan" => "Gt", 
			"LessThan" => "Lt", 
			"GreaterThanOrEqualTo" => "Geq", 
			"LessThanOrEqualTo" => "Leq", 
			"BeginsWith" => "BeginsWith", 
			"Contains" => "Contains", 
			"IsNull" => "IsNull", 
			_ => throw new ArgumentException(), 
		};
	}

	internal static SPList GetListByCachedUrl(SPWeb web, string url)
	{
		Guid value = Guid.Empty;
		SPList sPList = null;
		lock (urlToListId)
		{
			if (urlToListId.TryGetValue(url, out value))
			{
				try
				{
					bool catchAccessDeniedException = SPSecurity.CatchAccessDeniedException;
					try
					{
						SPSecurity.CatchAccessDeniedException = false;
						sPList = web.Lists.GetList(value, fetchMetadata: false);
					}
					catch
					{
						urlToListId.Remove(url);
						throw;
					}
					finally
					{
						SPSecurity.CatchAccessDeniedException = catchAccessDeniedException;
					}
				}
				catch (ArgumentException)
				{
					urlToListId.Remove(url);
					throw;
				}
				if (sPList.ID != value)
				{
					urlToListId.Remove(url);
					sPList = null;
				}
			}
			if (sPList == null)
			{
				bool catchAccessDeniedException2 = SPSecurity.CatchAccessDeniedException;
				try
				{
					SPSecurity.CatchAccessDeniedException = false;
					sPList = web.GetList(url);
					if (sPList != null)
					{
						urlToListId[url] = sPList.ID;
					}
				}
				catch
				{
					throw;
				}
				finally
				{
					SPSecurity.CatchAccessDeniedException = catchAccessDeniedException2;
				}
			}
		}
		return sPList;
	}

	internal static double GetValueFromList(SPListItem kpiItem, string slicer, out bool isFiltered, string mcColumn, string mcMember)
	{
		SharePointKpi sharePointKpi = (SharePointKpi)KpiFactory.GetKpi(kpiItem);
		double result = 0.0;
		using (SPSite sPSite = new SPSite(GetAsAbsoluteUrl(SPHttpUtility.UrlPathDecode(sharePointKpi.DataSource, allowHashParameter: false))))
		{
			using SPWeb sPWeb = sPSite.OpenWeb();
			SPView sPView = null;
			SPList listByCachedUrl;
			try
			{
				listByCachedUrl = GetListByCachedUrl(sPWeb, sharePointKpi.DataSource);
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(947206248u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "There is an error trying to get the list for the KPI. ListUrl: {0}. {1}", sharePointKpi.DataSource, ex.ToString());
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_ListnotFound_SpKpiError_Text));
			}
			catch (FileNotFoundException ex2)
			{
				ULS.SendTraceTag(947206249u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "The list for the KPI does not exist. ListUrl: {0}. {1}", sharePointKpi.DataSource, ex2.ToString());
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_ListnotFound_SpKpiError_Text));
			}
			catch (UnauthorizedAccessException ex3)
			{
				ULS.SendTraceTag(963130169u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "There is an error trying to get the list for the KPI. ListUrl: {0}. {1}", sharePointKpi.DataSource, ex3.ToString());
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiFieldValidation_Permission_Error_Text));
			}
			try
			{
				sPView = listByCachedUrl.Views[sharePointKpi.ListViewGuid];
			}
			catch (SPException ex4)
			{
				ULS.SendTraceTag(930493492u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "There is an error trying to get the view for the list. ListUrl: {0}. ViewGuid: {1}. {2}", sharePointKpi.DataSource, sharePointKpi.ListViewGuid.ToString(), ex4.ToString());
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_ViewnotFound_SpKpiError_Text));
			}
			catch (FileNotFoundException ex5)
			{
				ULS.SendTraceTag(930493493u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "The view for the list does not exist. ListUrl: {0}. ViewGuid: {1}. {2}", sharePointKpi.DataSource, sharePointKpi.ListViewGuid.ToString(), ex5.ToString());
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_ViewnotFound_SpKpiError_Text));
			}
			catch (ArgumentException)
			{
				foreach (SPView view in listByCachedUrl.Views)
				{
					if (view.Title == sharePointKpi.ListViewName)
					{
						sPView = listByCachedUrl.Views[view.ID];
						break;
					}
				}
				if (sPView == null)
				{
					throw;
				}
			}
			PortalSiteMapProvider currentNavSiteMapProviderNoEncode = PortalSiteMapProvider.CurrentNavSiteMapProviderNoEncode;
			PortalWebSiteMapNode webNode = currentNavSiteMapProviderNoEncode.FindSiteMapNode(sPWeb.ServerRelativeUrl) as PortalWebSiteMapNode;
			string valueForUICulture = listByCachedUrl.TitleResource.GetValueForUICulture(CultureInfo.InvariantCulture);
			PortalListSiteMapNode cachedList = currentNavSiteMapProviderNoEncode.GetCachedList(webNode, valueForUICulture, sPWeb);
			string empty = string.Empty;
			try
			{
				empty = cachedList.GetQueryForView(sharePointKpi.ListViewGuid);
			}
			catch (SPException ex7)
			{
				ULS.SendTraceTag(962948146u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "There is an error trying to get the list. ListUrl: {0}. {1}", sharePointKpi.DataSource, ex7.ToString());
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_CachedListNotFound_SpKpiError_Text));
			}
			catch (NullReferenceException ex8)
			{
				ULS.SendTraceTag(962948147u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "The cached list does not exist. ListUrl: {0}. {1}", sharePointKpi.DataSource, ex8.ToString());
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_CachedListNotFound_SpKpiError_Text));
			}
			if (string.IsNullOrEmpty(empty))
			{
				empty = "<OrderBy><FieldRef Name=\"FileLeafRef\" /></OrderBy>";
			}
			SPQuery filterListQuery = GetFilterListQuery(slicer, mcColumn, mcMember, empty, out isFiltered, listByCachedUrl, sPView, sharePointKpi);
			if (!sharePointKpi.PercentExpression)
			{
				result = GetResultFromListQuery(filterListQuery, sharePointKpi, listByCachedUrl);
			}
			else
			{
				bool isFiltered2;
				SPQuery filterListQuery2 = GetFilterListQuery(string.Empty, string.Empty, string.Empty, empty, out isFiltered2, listByCachedUrl, sPView, sharePointKpi);
				result = GetPercentResultFromListQuery(filterListQuery, filterListQuery2, sharePointKpi, listByCachedUrl, sPView);
			}
		}
		return result;
	}

	private static SPQuery GetFilterListQuery(string slicer, string mcColumn, string mcMember, string queryText, out bool isFiltered, SPList targetList, SPView targetView, SharePointKpi kpi)
	{
		SPFolder folderFromURL = GetFolderFromURL(kpi.DataSource);
		string text = string.Empty;
		isFiltered = false;
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = queryText;
		sPQuery.RowLimit = 200u;
		sPQuery.ViewFields = "<FieldRef Name=\"Title\"/>";
		if (!kpi.PercentExpression && !string.IsNullOrEmpty(kpi.ValueExpression) && !string.IsNullOrEmpty(kpi.ValueExpressionColumn))
		{
			SPQuery sPQuery2 = sPQuery;
			sPQuery2.ViewFields = sPQuery2.ViewFields + "<FieldRef Name=\"" + kpi.ValueExpressionColumn + "\"/>";
		}
		string text2 = string.Empty;
		if (!string.IsNullOrEmpty(mcColumn))
		{
			SPField sPField = targetList.Fields[new Guid(mcColumn)];
			string fieldNameAndType = sPField.InternalName + ":" + GetFieldTypeAsString(sPField);
			text2 = ((!string.IsNullOrEmpty(mcMember)) ? BuildOneItem(fieldNameAndType, SPHttpUtility.UrlPathDecode(mcMember, allowHashParameter: false), "IsEqualTo") : BuildOneItem(fieldNameAndType, SPHttpUtility.UrlPathDecode(mcMember, allowHashParameter: false), "IsNull"));
			ULS.SendTraceTag(946108517u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "SharePoint KPI multi-column member clause is: {0}", text2);
		}
		if (!string.IsNullOrEmpty(text2) && string.IsNullOrEmpty(slicer))
		{
			text = text2;
		}
		else if (string.IsNullOrEmpty(text2) && !string.IsNullOrEmpty(slicer))
		{
			text = slicer;
			isFiltered = true;
		}
		else if (!string.IsNullOrEmpty(text2) && !string.IsNullOrEmpty(slicer))
		{
			isFiltered = true;
			text = CombineItems(text2, slicer, "And");
		}
		if (!string.IsNullOrEmpty(text))
		{
			int num = sPQuery.Query.IndexOf("<Where>", StringComparison.OrdinalIgnoreCase);
			int num2 = sPQuery.Query.IndexOf("</Where>", StringComparison.OrdinalIgnoreCase);
			if (num >= 0 && num2 >= 0)
			{
				string query = checked(sPQuery.Query.Substring(num + 7, num2 - num - 7));
				sPQuery.Query = "<Where>" + CombineItems(query, text, "And") + "</Where>";
			}
			else
			{
				sPQuery.Query = "<Where>" + text + "</Where>";
			}
		}
		if (targetView != null && targetView.Scope == SPViewScope.Recursive)
		{
			sPQuery.ViewAttributes = "Scope=\"Recursive\"";
		}
		else
		{
			sPQuery.Folder = folderFromURL;
		}
		if (targetList.ServerTemplateCanCreateFolders)
		{
			sPQuery = CombineIgnoreFolders(targetList, sPQuery);
		}
		return sPQuery;
	}

	private static double GetResultFromListQuery(SPQuery filteredListQuery, SharePointKpi kpi, SPList targetList)
	{
		double result = 0.0;
		checked
		{
			if (string.IsNullOrEmpty(kpi.ValueExpression))
			{
				ContentIterator contentIterator = new ContentIterator();
				contentIterator.ProcessListItems(targetList, filteredListQuery, delegate
				{
					result += 1.0;
				}, (SPListItem item, Exception e) => true);
			}
			else
			{
				string valueExpressionOption = kpi.ValueExpressionOption;
				string column = kpi.ValueExpressionColumn;
				switch (valueExpressionOption)
				{
				case "Total":
				{
					ContentIterator contentIterator5 = new ContentIterator();
					contentIterator5.ProcessListItems(targetList, filteredListQuery, delegate(SPListItem item)
					{
						double? fieldValueDouble = GetFieldValueDouble(item, column);
						if (fieldValueDouble.HasValue)
						{
							result += fieldValueDouble.Value;
						}
					}, (SPListItem item, Exception e) => true);
					break;
				}
				case "Average":
				{
					int count2 = 0;
					ContentIterator contentIterator3 = new ContentIterator();
					contentIterator3.ProcessListItems(targetList, filteredListQuery, delegate(SPListItem item)
					{
						double? fieldValueDouble = GetFieldValueDouble(item, column);
						if (fieldValueDouble.HasValue)
						{
							result += fieldValueDouble.Value;
							count2++;
						}
					}, (SPListItem item, Exception e) => true);
					result /= count2;
					break;
				}
				case "Maximum":
				{
					result = double.MinValue;
					int count3 = 0;
					ContentIterator contentIterator4 = new ContentIterator();
					contentIterator4.ProcessListItems(targetList, filteredListQuery, delegate(SPListItem item)
					{
						double? fieldValueDouble = GetFieldValueDouble(item, column);
						if (fieldValueDouble.HasValue)
						{
							result = Math.Max(result, fieldValueDouble.Value);
							count3++;
						}
					}, (SPListItem item, Exception e) => true);
					if (count3 == 0)
					{
						result = 0.0;
					}
					break;
				}
				case "Minimun":
				{
					result = double.MaxValue;
					int count = 0;
					ContentIterator contentIterator2 = new ContentIterator();
					contentIterator2.ProcessListItems(targetList, filteredListQuery, delegate(SPListItem item)
					{
						double? fieldValueDouble = GetFieldValueDouble(item, column);
						if (fieldValueDouble.HasValue)
						{
							result = Math.Min(result, fieldValueDouble.Value);
							count++;
						}
					}, (SPListItem item, Exception e) => true);
					if (count == 0)
					{
						result = 0.0;
					}
					break;
				}
				}
			}
			return result;
		}
	}

	private static double GetPercentResultFromListQuery(SPQuery filteredListQuery, SPQuery denominatorQuery, SharePointKpi kpi, SPList targetList, SPView targetView)
	{
		double num = 0.0;
		double denominator = 0.0;
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessListItems(targetList, denominatorQuery, delegate
		{
			denominator += 1.0;
		}, (SPListItem item, Exception e) => true);
		if (denominator == 0.0)
		{
			return 0.0;
		}
		SPQuery sPQuery = new SPQuery();
		sPQuery.RowLimit = 200u;
		sPQuery.ViewFields = "<FieldRef Name=\"Title\"/>";
		sPQuery.Query = filteredListQuery.Query;
		int num2 = sPQuery.Query.IndexOf("<Where>", StringComparison.OrdinalIgnoreCase);
		int num3 = sPQuery.Query.IndexOf("</Where>", StringComparison.OrdinalIgnoreCase);
		checked
		{
			if (num2 >= 0 && num3 >= 0)
			{
				string query = sPQuery.Query.Substring(num2 + 7, num3 - num2 - 7);
				string query2 = kpi.ValueExpression.Substring(7, kpi.ValueExpression.Length - 15);
				sPQuery.Query = "<Where>" + CombineItems(query, query2, "And") + "</Where>";
			}
			else
			{
				sPQuery.Query = kpi.ValueExpression;
			}
			double numerator = 0.0;
			try
			{
				if (targetView != null && targetView.Scope == SPViewScope.Recursive)
				{
					sPQuery.ViewAttributes = "Scope=\"Recursive\"";
				}
				else
				{
					sPQuery.Folder = GetFolderFromURL(kpi.DataSource);
				}
				if (targetList.ServerTemplateCanCreateFolders)
				{
					sPQuery = CombineIgnoreFolders(targetList, sPQuery);
				}
				ContentIterator contentIterator2 = new ContentIterator();
				contentIterator2.ProcessListItems(targetList, sPQuery, delegate
				{
					numerator += 1.0;
				}, (SPListItem item, Exception e) => true);
			}
			catch (SPException ex)
			{
				ULS.SendExceptionTag(946108521u, ULSCat.msoulscat_SPS_BusinessData, ex, "An error occurred when trying get the number of items from the percent query: '{0}'. Possibly a column does not exist anymore or a mal-formatted query was formed.", sPQuery.Query);
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_SelectedColumnNotExists_SpKpiError_Text));
			}
			return numerator / denominator * 100.0;
		}
	}

	private static SPQuery CombineIgnoreFolders(SPList targetList, SPQuery query)
	{
		query.Query = CombineIgnoreFolders(targetList, query.Query);
		return query;
	}

	internal static string CombineIgnoreFolders(SPList targetList, string query)
	{
		string text = string.Empty;
		foreach (SPContentType contentType in targetList.ContentTypes)
		{
			if (contentType.Parent.Id == SPBuiltInContentTypeId.Folder)
			{
				text = contentType.Name;
				break;
			}
		}
		if (string.IsNullOrEmpty(text))
		{
			return query;
		}
		string text2 = string.Format(CultureInfo.InvariantCulture, "<Neq><FieldRef Name=\"ContentType\" /><Value Type=\"Text\">{0}</Value></Neq>", new object[1] { text });
		if (!string.IsNullOrEmpty(query))
		{
			int num = query.IndexOf("<Where>", StringComparison.Ordinal);
			int num2 = query.IndexOf("</Where>", StringComparison.Ordinal);
			if (num >= 0 && num2 >= 0)
			{
				string query2 = checked(query.Substring(num + 7, num2 - num - 7));
				query = "<Where>" + CombineItems(query2, text2, "And") + "</Where>";
			}
			else
			{
				query = "<Where>" + text2 + "</Where>";
			}
		}
		else
		{
			query = "<Where>" + text2 + "</Where>";
		}
		return query;
	}

	internal static SPFolder GetFolderFromURL(string url)
	{
		bool isParentFolder;
		return GetFolderFromURL(url, out isParentFolder);
	}

	internal static SPFolder GetFolderFromURL(string url, out bool isParentFolder)
	{
		isParentFolder = false;
		SPFolder sPFolder = null;
		if (string.IsNullOrEmpty(url))
		{
			return sPFolder;
		}
		using (SPSite sPSite = new SPSite(url))
		{
			using SPWeb sPWeb = sPSite.OpenWeb();
			SPList listByCachedUrl;
			try
			{
				listByCachedUrl = GetListByCachedUrl(sPWeb, url);
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(926446446u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "There is an error trying to get the list for the KPI. ListUrl: {0}. {1}", url, ex.ToString());
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_ListnotFound_SpKpiError_Text));
			}
			catch (FileNotFoundException ex2)
			{
				ULS.SendTraceTag(926446447u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "The folder at the URL does not exist. ListUrl: {0}. {1}", url, ex2.ToString());
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_ListnotFound_SpKpiError_Text));
			}
			try
			{
				object fileOrFolderObject = sPWeb.GetFileOrFolderObject(url);
				sPFolder = fileOrFolderObject as SPFolder;
				if (sPFolder == null && fileOrFolderObject is SPFile sPFile)
				{
					sPFolder = sPFile.ParentFolder;
					isParentFolder = true;
				}
			}
			catch (SPException ex3)
			{
				ULS.SendTraceTag(926446448u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "There is an error trying to get the folder from the URL. ListUrl: {0}. {1}", url, ex3.ToString());
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_FoldernotFound_SpKpiError_Text));
			}
			catch (FileNotFoundException ex4)
			{
				ULS.SendTraceTag(926446449u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "The folder at the URL does not exist. ListUrl: {0}. {1}", url, ex4.ToString());
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_FoldernotFound_SpKpiError_Text));
			}
			if (listByCachedUrl.BaseType == SPBaseType.DocumentLibrary)
			{
				try
				{
					SPListItem listItem = sPWeb.GetListItem(sPFolder.ServerRelativeUrl);
					if (listItem == null)
					{
						sPFolder = null;
					}
				}
				catch (SPException ex5)
				{
					sPFolder = null;
					ULS.SendTraceTag(926446450u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "There is an error trying to get the folder for the KPI. ListUrl: {0}. {1}", url, ex5.ToString());
					throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_FoldernotFound_SpKpiError_Text));
				}
				catch (FileNotFoundException ex6)
				{
					sPFolder = null;
					ULS.SendTraceTag(926446451u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "The list for the KPI does not exist. ListUrl: {0}. {1}", url, ex6.ToString());
					throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_FoldernotFound_SpKpiError_Text));
				}
			}
		}
		return sPFolder;
	}

	public static string GetFieldTypeAsString(SPField field)
	{
		if (field is SPFieldCalculated sPFieldCalculated)
		{
			return sPFieldCalculated.OutputType.ToString();
		}
		return field.TypeAsString;
	}

	private static double? GetFieldValueDouble(SPListItem item, string fieldName)
	{
		SPField fieldByInternalName = item.Fields.GetFieldByInternalName(fieldName);
		object obj = item[fieldByInternalName.Id];
		double? result;
		string text;
		if (obj == null)
		{
			result = null;
		}
		else if ((text = obj as string) != null && string.IsNullOrEmpty(text))
		{
			result = null;
		}
		else if (obj is double)
		{
			result = (double)obj;
		}
		else if (text != null && text.Contains(";#"))
		{
			string[] array = text.Split(new string[1] { ";#" }, StringSplitOptions.None);
			result = ((array.Length != 2 || !double.TryParse(array[1], NumberStyles.Any, CultureInfo.InvariantCulture, out var result2)) ? ((double?)null) : new double?(result2));
		}
		else
		{
			result = null;
		}
		return result;
	}

	internal static void GetValueFromWorkbook(string sessionID, string cellAddress, out double value, out string formattedValue)
	{
		value = double.NaN;
		formattedValue = null;
		object cellA;
		object cellA2;
		try
		{
			using ExcelService excelService = new ExcelService();
			cellA = excelService.GetCellA1(sessionID, string.Empty, cellAddress, formatted: false, out var status);
			LogEcsStatus(status);
			cellA2 = excelService.GetCellA1(sessionID, string.Empty, cellAddress, formatted: true, out status);
			LogEcsStatus(status);
		}
		catch (ArgumentException ex)
		{
			ULS.SendExceptionTag(946108522u, ULSCat.msoulscat_SPS_BusinessData, ex, "An error has occured trying to get value from a workbook. Maybe Cell address is not valid? Workbook: {0}, CellAddress: {1}.", sessionID, cellAddress);
			throw;
		}
		catch (SoapException ex2)
		{
			ULS.SendExceptionTag(946108523u, ULSCat.msoulscat_SPS_BusinessData, ex2, "An error has occured trying to get value from a workbook. Workbook: {0}, CellAddress: {1}.", sessionID, cellAddress);
			throw new ArgumentException(ex2.Message);
		}
		try
		{
			if (cellA is CellError)
			{
				throw new FormatException(cellA.ToString());
			}
			if (cellA == null)
			{
				throw new FormatException();
			}
			value = Convert.ToDouble(cellA, CultureInfo.CurrentCulture);
		}
		catch (FormatException ex3)
		{
			ULS.SendExceptionTag(946108524u, ULSCat.msoulscat_SPS_BusinessData, ex3, "The selected cell: {0} in session: {1} does not contain a number.", cellAddress, sessionID);
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_CellNotANumber_ExcelKpiError_Text));
		}
		catch (OverflowException ex4)
		{
			ULS.SendExceptionTag(1647655281u, ULSCat.msoulscat_SPS_BusinessData, ex4, "The selected cell: {0} in session: {1} was either too large or too small for a Double.", cellAddress, sessionID);
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_Overflow_Text));
		}
		formattedValue = ((cellA2 == null) ? value.ToString(CultureInfo.CurrentCulture) : Convert.ToString(cellA2, CultureInfo.CurrentCulture));
	}

	internal static string GetSessionIDFromWorkbook(string workbookUrl)
	{
		string result = string.Empty;
		workbookUrl = GetAsAbsoluteUrl(workbookUrl);
		try
		{
			Status[] status;
			using (ExcelService excelService = new ExcelService())
			{
				result = excelService.OpenWorkbook(workbookUrl, CultureInfo.CurrentUICulture.Name, CultureInfo.CurrentCulture.Name, out status);
			}
			LogEcsStatus(status);
			return result;
		}
		catch (WebException ex)
		{
			ULS.SendTraceTag(942762872u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "An error has occured trying to get session from a workbook.  Workbook: {0}.", workbookUrl);
			throw new ArgumentException(ex.Message);
		}
		catch (SoapException ex2)
		{
			ULS.SendTraceTag(942762873u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "An error has occured trying to get session from a workbook.  Workbook: {0}.", workbookUrl);
			throw new ArgumentException(ex2.Message);
		}
	}

	internal static void CloseExcelSession(string sessionID)
	{
		if (string.IsNullOrEmpty(sessionID))
		{
			return;
		}
		try
		{
			Status[] status;
			using (ExcelService excelService = new ExcelService())
			{
				excelService.CloseWorkbook(sessionID, out status);
			}
			LogEcsStatus(status);
		}
		catch (SoapException ex)
		{
			ULS.SendExceptionTag(947206250u, ULSCat.msoulscat_SPS_BusinessData, ex, "An error has occured trying to close session. sessionID: {0}.", sessionID);
			throw new ArgumentException(ex.Message);
		}
	}

	internal static bool IsListUrlValid(string listUrl)
	{
		bool result = false;
		if (!string.IsNullOrEmpty(listUrl) && isValidUrl(listUrl))
		{
			bool catchAccessDeniedException = SPSecurity.CatchAccessDeniedException;
			try
			{
				using SPSite sPSite = new SPSite(GetAsAbsoluteUrl(SPHttpUtility.UrlPathDecode(listUrl, allowHashParameter: false)));
				using SPWeb sPWeb = sPSite.OpenWeb();
				SPSecurity.CatchAccessDeniedException = false;
				SPList list = sPWeb.GetList(listUrl);
				result = list != null;
			}
			catch
			{
				result = false;
			}
			finally
			{
				SPSecurity.CatchAccessDeniedException = catchAccessDeniedException;
			}
		}
		return result;
	}

	internal static bool IsVirtualList(string listUrl)
	{
		bool result = false;
		if (!string.IsNullOrEmpty(listUrl))
		{
			bool catchAccessDeniedException = SPSecurity.CatchAccessDeniedException;
			try
			{
				using SPSite sPSite = new SPSite(GetAsAbsoluteUrl(SPHttpUtility.UrlPathDecode(listUrl, allowHashParameter: false)));
				using SPWeb sPWeb = sPSite.OpenWeb();
				SPSecurity.CatchAccessDeniedException = false;
				SPList list = sPWeb.GetList(listUrl);
				result = list != null && list.DataSource != null;
			}
			catch
			{
				result = false;
			}
			finally
			{
				SPSecurity.CatchAccessDeniedException = catchAccessDeniedException;
			}
		}
		return result;
	}

	internal static SPList GetKpiList(SPWeb web, string listUrl)
	{
		listUrl = GetAsAbsoluteUrl(listUrl);
		SPList result = null;
		if (!string.IsNullOrEmpty(listUrl))
		{
			try
			{
				SPList listByCachedUrl = GetListByCachedUrl(web, listUrl);
				SPContentTypeId id = new SPContentTypeId("0x00A7470EADF4194e2e9ED1031B61DA0884");
				for (int i = 0; i < listByCachedUrl.ContentTypes.Count; i = checked(i + 1))
				{
					if (listByCachedUrl.ContentTypes[i].Id.IsChildOf(id))
					{
						result = listByCachedUrl;
						break;
					}
				}
			}
			catch (Exception)
			{
				result = null;
			}
		}
		return result;
	}

	internal static SPListItem GetKpiByID(Dictionary<int, SPListItem> listItems, int ID)
	{
		SPListItem value = null;
		if (listItems.TryGetValue(ID, out value))
		{
			return value;
		}
		return value;
	}

	internal static Dictionary<int, SPListItem> GetKpiListItems(SPList kpiList)
	{
		Dictionary<int, SPListItem> listItems = new Dictionary<int, SPListItem>();
		if (kpiList == null)
		{
			return null;
		}
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessListItems(kpiList, delegate(SPListItem item)
		{
			listItems.Add(item.ID, item);
		}, (SPListItem item, Exception e) => false);
		return listItems;
	}

	internal static List<int> GetKpiListItemIds(SPList kpiList)
	{
		Dictionary<int, SPListItem> kpiListItems = GetKpiListItems(kpiList);
		return new List<int>(kpiListItems.Keys);
	}

	internal static bool GetIsKpiList(string listUrl)
	{
		using SPSite sPSite = new SPSite(GetAsAbsoluteUrl(listUrl));
		using SPWeb web = sPSite.OpenWeb();
		return GetKpiList(web, listUrl) != null;
	}

	internal static string GetUrlFromProperty(SPListItem listItem, Guid fieldGuid)
	{
		object obj = listItem[fieldGuid];
		if (obj != null)
		{
			SPField sPField = listItem.Fields[fieldGuid];
			if (obj is string value)
			{
				SPFieldUrlValue sPFieldUrlValue = sPField.GetFieldValue(value) as SPFieldUrlValue;
				Uri uri = new Uri(GetAsAbsoluteUrl(sPFieldUrlValue.Url));
				if ((string.Compare(uri.Scheme, "http", StringComparison.OrdinalIgnoreCase) == 0 && uri.Port == 80) || (string.Compare(uri.Scheme, "https", StringComparison.OrdinalIgnoreCase) == 0 && uri.Port == 443))
				{
					return uri.AbsoluteUri;
				}
				return uri.OriginalString;
			}
		}
		return string.Empty;
	}

	internal static string GetHTMLEncodedUrl(string url)
	{
		return SPHttpUtility.HtmlEncode(SPHttpUtility.UrlPathDecode(url, allowHashParameter: false));
	}

	internal static string CreateWSSUrlProperty(string url)
	{
		string text = url.Replace(",", ",,");
		return text + ", " + url;
	}

	internal static bool isValidUrl(string url)
	{
		bool result = false;
		if (Uri.TryCreate(url, UriKind.RelativeOrAbsolute, out var result2))
		{
			if (result2.IsAbsoluteUri)
			{
				result = string.Compare(result2.Scheme, "http", StringComparison.OrdinalIgnoreCase) == 0 || string.Compare(result2.Scheme, "https", StringComparison.OrdinalIgnoreCase) == 0;
			}
			else if (result2.OriginalString.StartsWith("/", StringComparison.Ordinal))
			{
				result = true;
			}
		}
		return result;
	}

	internal static bool isValidSharePointUrl(string url)
	{
		bool flag = isValidUrl(url);
		if (flag)
		{
			try
			{
				flag = SPContext.Current.Web.GetObject(url) != null;
			}
			catch (Exception)
			{
				flag = false;
			}
		}
		return flag;
	}

	internal static void getASKPIInfo(KPIConsts.ODCData connectionInfo, out Hashtable displayFolder, out Hashtable kpiParent)
	{
		displayFolder = new Hashtable();
		kpiParent = new Hashtable();
		displayFolder.Add("AllKpis", new ArrayList());
		OpenConnectionAndCube(connectionInfo, out var _, out var cube);
		KpiCollection.Enumerator enumerator = cube.Kpis.GetEnumerator();
		while (enumerator.MoveNext())
		{
			Microsoft.AnalysisServices.AdomdClient.Kpi current = enumerator.Current;
			((ArrayList)displayFolder["AllKpis"]).Add(current.Name);
			if (displayFolder.ContainsKey(current.DisplayFolder))
			{
				((ArrayList)displayFolder[current.DisplayFolder]).Add(current.Name);
			}
			else
			{
				ArrayList arrayList = new ArrayList();
				arrayList.Add(current.Name);
				displayFolder.Add(current.DisplayFolder, arrayList);
			}
			if (current.Properties["KPI_PARENT_KPI_NAME"].Value != null && current.Properties["KPI_PARENT_KPI_NAME"].Value.ToString().Length > 0)
			{
				if (kpiParent.ContainsKey(current.Properties["KPI_PARENT_KPI_NAME"].Value))
				{
					((ArrayList)kpiParent[current.Properties["KPI_PARENT_KPI_NAME"].Value]).Add(current.Name);
					continue;
				}
				ArrayList arrayList2 = new ArrayList();
				arrayList2.Add(current.Name);
				kpiParent.Add(current.Properties["KPI_PARENT_KPI_NAME"].Value, arrayList2);
			}
		}
	}

	internal static KPIConsts.ASKPIData getASKPI(KPIConsts.ODCData connectionInfo, string kpiName)
	{
		KPIConsts.ASKPIData aSKPIData = new KPIConsts.ASKPIData();
		OpenConnectionAndCube(connectionInfo, out var asConnection, out var cube);
		checked
		{
			try
			{
				Microsoft.AnalysisServices.AdomdClient.Kpi kpi;
				try
				{
					kpi = cube.Kpis[kpiName];
				}
				catch (ArgumentException ex)
				{
					ULS.SendExceptionTag(930115641u, ULSCat.msoulscat_SPS_BusinessData, ex, "Cannot connect to kpi {0} in cube {1}.", kpiName, connectionInfo.Cube);
					throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_KpiNotFound_AsKpiError_Text));
				}
				if (string.IsNullOrEmpty((string)kpi.Properties["KPI_VALUE"].Value))
				{
					ULS.SendTraceTag(930115681u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "The AS KPI does not contain value.  Value: {0}", (string)kpi.Properties["KPI_VALUE"].Value);
					throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_KpiNotEnoughInformation_AsKpiError_Text));
				}
				MdxKpiCommandBuilder mdxKpiCommandBuilder = new MdxKpiCommandBuilder();
				mdxKpiCommandBuilder.Connection = asConnection;
				mdxKpiCommandBuilder.Kpi = kpi;
				try
				{
					CellSet cellSet = mdxKpiCommandBuilder.GetCommand().ExecuteCellSet();
					aSKPIData.AsKpiValue = cellSet.Cells[0].FormattedValue;
					int num = 1;
					if (mdxKpiCommandBuilder.HasGoalMeasureName)
					{
						aSKPIData.Goal = cellSet.Cells[num].FormattedValue;
						num++;
					}
					else
					{
						aSKPIData.Goal = string.Empty;
					}
					if (mdxKpiCommandBuilder.HasStatusMeasureName)
					{
						aSKPIData.Status = cellSet.Cells[num].FormattedValue;
						num++;
					}
					if (mdxKpiCommandBuilder.HasTrendMeasureName)
					{
						aSKPIData.Trend = cellSet.Cells[num].FormattedValue;
						num++;
					}
				}
				catch (AdomdErrorResponseException ex2)
				{
					ULS.SendTraceTag(930115682u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Cannot get the value from the AS KPI {0} in cube {1}.  Exception: {2}", kpiName, cube.Name, ex2.ToString());
					throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_KpiASException_AsKpiError_Text));
				}
				aSKPIData.Name = kpi.Name;
				aSKPIData.Description = kpi.Description;
				if (kpi.Properties["KPI_PARENT_KPI_NAME"].Value != null)
				{
					aSKPIData.ParentIndicator = kpi.Properties["KPI_PARENT_KPI_NAME"].Value.ToString();
				}
				if (kpi.Properties["KPI_CURRENT_TIME_MEMBER"].Value != null)
				{
					aSKPIData.DefaultTimeSlice = kpi.Properties["KPI_CURRENT_TIME_MEMBER"].Value.ToString();
				}
				Dictionary<string, ArrayList> asKpiParentChild = getAsKpiParentChild(cube);
				if (asKpiParentChild.ContainsKey(kpi.Name))
				{
					aSKPIData.ChildIndicators = asKpiParentChild[kpi.Name].Count;
				}
			}
			finally
			{
				asConnection.Close();
			}
			return aSKPIData;
		}
	}

	internal static KPIConsts.KPIData getASKPIRendering(KPIConsts.ODCData connectionInfo, string kpiName, bool includeChildren, string slicer, string odcFilePath, string mcMemberName)
	{
		KPIConsts.KPIData kpiData = new KPIConsts.KPIData();
		OpenConnectionAndCube(connectionInfo, out var asConnection, out var cube);
		try
		{
			bool filtered = false;
			Microsoft.AnalysisServices.AdomdClient.Kpi kpi;
			try
			{
				kpi = cube.Kpis[kpiName];
			}
			catch (ArgumentException ex)
			{
				asConnection.Close();
				ULS.SendExceptionTag(930115683u, ULSCat.msoulscat_SPS_BusinessData, ex, "Cannot connect to kpi {0} in cube {1}.", kpiName, connectionInfo.Cube);
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_KpiNotFound_AsKpiError_Text));
			}
			if (string.IsNullOrEmpty((string)kpi.Properties["KPI_VALUE"].Value))
			{
				asConnection.Close();
				ULS.SendTraceTag(930115684u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "The AS KPI does not contain value.  Value: {0}.", (string)kpi.Properties["KPI_VALUE"].Value);
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_KpiNotEnoughInformation_AsKpiError_Text));
			}
			MdxKpiCommandBuilder mdxKpiCommandBuilder = new MdxKpiCommandBuilder();
			mdxKpiCommandBuilder.Connection = asConnection;
			if (!string.IsNullOrEmpty(mcMemberName))
			{
				mdxKpiCommandBuilder.AddSlice(mcMemberName);
			}
			string[] array = ((!string.IsNullOrEmpty(slicer)) ? slicer.Split(new char[1] { ';' }, StringSplitOptions.RemoveEmptyEntries) : new string[0]);
			if (array.Length > 0 && !string.IsNullOrEmpty(mcMemberName))
			{
				Member member = (Member)cube.GetSchemaObject(SchemaObjectType.ObjectTypeMember, mcMemberName);
				Dimension parentDimension = member.ParentLevel.ParentHierarchy.ParentDimension;
				string[] array2 = array;
				foreach (string text in array2)
				{
					string uniqueName = text;
					if (text.Trim().StartsWith("{", StringComparison.OrdinalIgnoreCase))
					{
						uniqueName = text.Trim(' ', '{').Split(new char[1] { ',' }, StringSplitOptions.RemoveEmptyEntries)[0];
					}
					Member member2 = (Member)cube.GetSchemaObject(SchemaObjectType.ObjectTypeMember, uniqueName);
					Dimension parentDimension2 = member2.ParentLevel.ParentHierarchy.ParentDimension;
					if (!parentDimension2.Equals(parentDimension))
					{
						mdxKpiCommandBuilder.AddSlice(text);
						filtered = true;
					}
				}
			}
			else
			{
				string[] array3 = array;
				foreach (string slice in array3)
				{
					mdxKpiCommandBuilder.AddSlice(slice);
					filtered = true;
				}
			}
			GetOneKpiData(kpi, mdxKpiCommandBuilder, out kpiData);
			kpiData.Filtered = filtered;
			if (includeChildren)
			{
				Dictionary<string, ArrayList> asKpiParentChild = getAsKpiParentChild(cube);
				if (asKpiParentChild.ContainsKey(kpiName))
				{
					GetChildKpis(asKpiParentChild, kpiName, cube, kpiData, mdxKpiCommandBuilder);
				}
			}
		}
		finally
		{
			asConnection.Close();
		}
		return kpiData;
	}

	internal static void GetChildKpis(Dictionary<string, ArrayList> childKpis, string kpiName, CubeDef cube, KPIConsts.KPIData kpiData, MdxKpiCommandBuilder commandBuilder)
	{
		if (!childKpis.ContainsKey(kpiName))
		{
			return;
		}
		ArrayList arrayList = childKpis[kpiName];
		kpiData.ChildKpis = new KPIConsts.KPIData[arrayList.Count];
		for (int i = 0; i < arrayList.Count; i = checked(i + 1))
		{
			KPIConsts.KPIData kpiData2 = null;
			GetOneKpiData(cube.Kpis[(string)arrayList[i]], commandBuilder, out kpiData2);
			kpiData.ChildKpis[i] = kpiData2;
			if (childKpis.ContainsKey(kpiData2.Name))
			{
				GetChildKpis(childKpis, kpiData2.Name, cube, kpiData2, commandBuilder);
			}
		}
	}

	internal static void GetOneKpiData(Microsoft.AnalysisServices.AdomdClient.Kpi kpi, MdxKpiCommandBuilder commandBuilder, out KPIConsts.KPIData kpiData)
	{
		kpiData = new KPIConsts.KPIData();
		checked
		{
			try
			{
				commandBuilder.Kpi = kpi;
				CellSet cellSet = commandBuilder.GetCommand().ExecuteCellSet();
				Cell cell = cellSet.Cells[0];
				if (cell.Value == null)
				{
					kpiData.Value = double.MinValue;
				}
				else
				{
					kpiData.FormattedValue = cell.FormattedValue;
					double result;
					if (kpiData.Value.GetType() == typeof(double) && kpiData.Value != double.MinValue)
					{
						kpiData.Value = (double)cell.Value;
					}
					else if (double.TryParse(cell.Value.ToString(), out result))
					{
						kpiData.Value = result;
					}
				}
				int num = 1;
				if (commandBuilder.HasGoalMeasureName)
				{
					kpiData.FormattedGoal = cellSet.Cells[num].FormattedValue;
					num++;
				}
				else
				{
					kpiData.FormattedGoal = string.Empty;
				}
				if (commandBuilder.HasStatusMeasureName)
				{
					kpiData.StatusIcon = NormalizedStatus(Convert.ToDouble(cellSet.Cells[num].Value, CultureInfo.CurrentCulture));
					num++;
				}
				else
				{
					kpiData.StatusIcon = double.MinValue;
				}
				if (commandBuilder.HasTrendMeasureName)
				{
					kpiData.TrendIcon = NormalizedTrend(Convert.ToDouble(cellSet.Cells[num].Value, CultureInfo.CurrentCulture));
					num++;
				}
				else
				{
					kpiData.TrendIcon = double.MinValue;
				}
				kpiData.Name = kpi.Name;
				kpiData.Description = kpi.Description;
			}
			catch (AdomdErrorResponseException ex)
			{
				ULS.SendTraceTag(959657570u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Monitorable, "Cannot get kpi value. KPI: {0}, Command: {1}. {2}", kpi.Name, commandBuilder.GetCommand().CommandText, ex.ToString());
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_KpiASException_AsKpiError_Text));
			}
		}
	}

	internal static string GetStatusIconImgTag(double status, string iconPrefix)
	{
		return string.Format(CultureInfo.CurrentCulture, "<img src=\"{0}\" alt=\"{1}\" style=\"border-width:0px;\" width=\"16px\" height=\"16px\" />", new object[2]
		{
			getIconLink(status, iconPrefix),
			getStatusIconAltText(status)
		});
	}

	internal static string GetTrendIconImgTag(double trend, string iconPrefix)
	{
		return string.Format(CultureInfo.CurrentCulture, "<img src=\"{0}\" alt=\"{1}\" style=\"border-width:0px;\" width=\"16px\" height=\"16px\" />", new object[2]
		{
			getTrendIconLink(trend, iconPrefix),
			getTrendIconAltText(trend)
		});
	}

	internal static string getIconLink(double status, string iconPrefix)
	{
		if (status == -1.0)
		{
			return ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, iconPrefix + "-2.GIF");
		}
		if (status == 0.0)
		{
			return ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, iconPrefix + "-1.GIF");
		}
		if (status == 1.0)
		{
			return ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, iconPrefix + "-0.GIF");
		}
		ULS.SendTraceTag(930115686u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Why is status not normalized!  status: {0}", status);
		return "";
	}

	internal static string getTrendIconLink(double trend, string iconPrefix)
	{
		if (trend == 1.0)
		{
			return ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, iconPrefix + "-0.GIF");
		}
		if (trend == 0.5)
		{
			return ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, iconPrefix + "-1.GIF");
		}
		if (trend == 0.0)
		{
			return ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, iconPrefix + "-2.GIF");
		}
		if (trend == -0.5)
		{
			return ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, iconPrefix + "-3.GIF");
		}
		if (trend == -1.0)
		{
			return ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, iconPrefix + "-4.GIF");
		}
		ULS.SendTraceTag(930115687u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Why is trend not normalized!  trend: {0}", trend);
		return "";
	}

	internal static string getStatusIconAltText(double status)
	{
		string result = "";
		if (status == -1.0)
		{
			result = StringResourceManager.GetString(LocStringId.KpiListWebPart_Problem_IconAlt_Text);
		}
		else if (status == 0.0)
		{
			result = StringResourceManager.GetString(LocStringId.KpiListWebPart_Warning_IconAlt_Text);
		}
		else if (status == 1.0)
		{
			result = StringResourceManager.GetString(LocStringId.KpiListWebPart_Ok_IconAlt_Text);
		}
		else
		{
			ULS.SendTraceTag(930115688u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "why is status not normalized");
		}
		return result;
	}

	internal static string getTrendIconAltText(double trend)
	{
		string result = "";
		if (trend == -1.0)
		{
			result = StringResourceManager.GetString(LocStringId.KpiListWebPart_Down_TrendAlt_Text);
		}
		else if (trend == 0.0)
		{
			result = StringResourceManager.GetString(LocStringId.KpiListWebPart_Level_TrendAlt_Text);
		}
		else if (trend == 1.0)
		{
			result = StringResourceManager.GetString(LocStringId.KpiListWebPart_Up_TrendAlt_Text);
		}
		else if (trend == 0.5)
		{
			result = StringResourceManager.GetString(LocStringId.KpiListWebPart_Increasing_TrendAlt_Text);
		}
		else if (trend == -0.5)
		{
			result = StringResourceManager.GetString(LocStringId.KpiListWebPart_Decreasing_TrendAlt_Text);
		}
		else
		{
			ULS.SendTraceTag(930115689u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "why is trend not normalized");
		}
		return result;
	}

	internal static string GetDefaultDetailLink(SPList kpiList, SPListItem currentKpi)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(kpiList.RootFolder.ServerRelativeUrl);
		stringBuilder.Append("/");
		stringBuilder.Append("DispForm.aspx");
		stringBuilder.Append("?");
		stringBuilder.Append("ID");
		stringBuilder.Append("=");
		stringBuilder.Append(currentKpi.ID);
		return kpiList.ParentWeb.Site.MakeFullUrl(stringBuilder.ToString());
	}

	internal static double NormalizedStatus(double status)
	{
		if (status >= 0.3333)
		{
			return 1.0;
		}
		if (status < -0.3333)
		{
			return -1.0;
		}
		return 0.0;
	}

	internal static double NormalizedTrend(double trend)
	{
		if (trend >= 1.0)
		{
			return 1.0;
		}
		if (trend <= -1.0)
		{
			return -1.0;
		}
		if (trend > 0.0 && trend < 1.0)
		{
			return 0.5;
		}
		if (trend > -1.0 && trend < 0.0)
		{
			return -0.5;
		}
		return 0.0;
	}

	internal static Dictionary<string, ArrayList> getAsKpiParentChild(CubeDef cube)
	{
		Dictionary<string, ArrayList> dictionary = new Dictionary<string, ArrayList>();
		KpiCollection.Enumerator enumerator = cube.Kpis.GetEnumerator();
		while (enumerator.MoveNext())
		{
			Microsoft.AnalysisServices.AdomdClient.Kpi current = enumerator.Current;
			string text = current.Properties["KPI_PARENT_KPI_NAME"].Value as string;
			if (!string.IsNullOrEmpty(text))
			{
				if (dictionary.ContainsKey(text))
				{
					dictionary[text].Add(current.Name);
					continue;
				}
				ArrayList arrayList = new ArrayList();
				arrayList.Add(current.Name);
				dictionary.Add(text, arrayList);
			}
		}
		return dictionary;
	}

	internal static KPIConsts.ODCData GetODCData(string filename)
	{
		string fileContent = null;
		bool catchAccessDeniedException = SPSecurity.CatchAccessDeniedException;
		try
		{
			using SPSite sPSite = new SPSite(GetAsAbsoluteUrl(SPHttpUtility.UrlPathDecode(filename, allowHashParameter: false)));
			using SPWeb sPWeb = sPSite.OpenWeb();
			SPSecurity.CatchAccessDeniedException = false;
			object obj = sPWeb.GetObject(filename);
			SPFile sPFile = ((obj is SPListItem sPListItem) ? sPListItem.File : (obj as SPFile));
			if (sPFile == null || sPFile.Length > 1000000)
			{
				ULS.SendTraceTag(909342262u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Will not load the ODC file: {0}.  File does not exsit or file is too big", filename);
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_ODCNotValid_Error_Text));
			}
			using Stream stream = sPFile.OpenBinaryStream();
			StreamReader streamReader = new StreamReader(stream);
			fileContent = streamReader.ReadToEnd();
			streamReader.Close();
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(930115690u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Cannot load the ODC file: {0}.  Exception: {1}", filename, ex);
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_ODCNotExist_Error_Text));
		}
		catch (FileNotFoundException ex2)
		{
			ULS.SendTraceTag(930115691u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Cannot load the ODC file: {0}.  Exception: {1}", filename, ex2);
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_ODCNotExist_Error_Text));
		}
		catch (UriFormatException ex3)
		{
			ULS.SendTraceTag(930115692u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Cannot load the ODC file: {0}.  Exception: {1}", filename, ex3);
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_ODCNotExist_Error_Text));
		}
		catch (UnauthorizedAccessException ex4)
		{
			ULS.SendTraceTag(1664561263u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Cannot load the ODC file: {0}.  Exception: {1}", filename, ex4);
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_ODCNotExist_Error_Text));
		}
		finally
		{
			SPSecurity.CatchAccessDeniedException = catchAccessDeniedException;
		}
		return GetODCDataFromString(fileContent, filename);
	}

	internal static KPIConsts.ODCData GetODCDataFromString(string fileContent, string filename)
	{
		KPIConsts.ODCData oDCData = new KPIConsts.ODCData();
		int num = fileContent.IndexOf("<xml id=msodc>");
		if (num < 0)
		{
			ULS.SendTraceTag(930115693u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Cannot find the xml island in odc file: {0}.  Looking for tag msodc", filename);
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_ODCNotValid_Error_Text));
		}
		int num2 = fileContent.IndexOf("</xml>", num);
		if (num2 < 0)
		{
			ULS.SendTraceTag(930115694u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Cannot find the end of the xml island in odc file: {0}.  Looking for end tag for msodc", filename);
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_ODCNotValid_Error_Text));
		}
		string s = checked(fileContent.Substring(num + 14, num2 - (num + 14)));
		try
		{
			XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(s));
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			while (xmlTextReader.Read())
			{
				if (xmlTextReader.NodeType != XmlNodeType.Element)
				{
					continue;
				}
				if (string.Compare(xmlTextReader.Name, "odc:ConnectionString", StringComparison.OrdinalIgnoreCase) == 0)
				{
					oDCData.ConnectionString = readValue(xmlTextReader);
				}
				else if (string.Compare(xmlTextReader.Name, "odc:CommandType", StringComparison.OrdinalIgnoreCase) == 0)
				{
					string text = readValue(xmlTextReader);
					if (text != "Cube")
					{
						ULS.SendTraceTag(930115695u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "The command type for odc file: {0} is not cube.  The command type is: {1}", filename, text);
						throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_ODCNoCubeSpecified_Error_Text));
					}
				}
				else if (string.Compare(xmlTextReader.Name, "odc:CommandText", StringComparison.OrdinalIgnoreCase) == 0)
				{
					oDCData.Cube = readValue(xmlTextReader);
				}
				else if (string.Compare(xmlTextReader.Name, "odc:CredentialsMethod", StringComparison.OrdinalIgnoreCase) == 0)
				{
					oDCData.CredentialsMethod = readValue(xmlTextReader);
					if (oDCData.CredentialsMethod != "None" && oDCData.CredentialsMethod != "Integrated" && oDCData.CredentialsMethod != "Stored")
					{
						ULS.SendTraceTag(930115696u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "The credentials method specified in odc file: {0} is not supported (should be None, Integrated, or Stored).  The credentials type in the odc file is: {1}", filename, oDCData.CredentialsMethod);
						throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_ODCCredentialsMethodNotSupported_Error_Text));
					}
				}
				else if (string.Compare(xmlTextReader.Name, "odc:SSOApplicationID", StringComparison.OrdinalIgnoreCase) == 0)
				{
					oDCData.SSOID = readValue(xmlTextReader);
				}
			}
		}
		catch (XmlException ex)
		{
			ULS.SendExceptionTag(930115697u, ULSCat.msoulscat_SPS_BusinessData, ex, "Incorrect xml data in odc file: {0}. Exception: {1}", filename);
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_ODCNotValid_Error_Text));
		}
		if (string.IsNullOrEmpty(oDCData.CredentialsMethod))
		{
			oDCData.CredentialsMethod = "Integrated";
		}
		else if (oDCData.CredentialsMethod == "Stored" && string.IsNullOrEmpty(oDCData.SSOID))
		{
			ULS.SendTraceTag(930115698u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "SSO ID is missing in odc file: {0}.  If the credentials method is Stored, a SSOID must be provided", filename);
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_ODCSSOIDMissing_Error_Text));
		}
		return oDCData;
	}

	internal static void PopulateIconDropDown(DropDownList IconSetDropDown)
	{
		IconSetDropDown.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.KpiListWebPart_Default_Icon_Text), "KpiIconDefault"));
		IconSetDropDown.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.KpiListWebPart_Normal_Icon_Text), "KpiIconNormal"));
		IconSetDropDown.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.KpiListWebPart_Peppers_Icon_Text), "KpiIconPeppers"));
		IconSetDropDown.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.KpiListWebPart_PepperAlarm_Icon_Text), "KpiIconPepperAlarm"));
	}

	internal static void PopulateViewsDropDown(SPViewCollection views, DropDownList dropdown, string selectedValue, string selectedText, SPList list)
	{
		dropdown.Items.Clear();
		SPView defaultView = list.DefaultView;
		Guid guid = Guid.Empty;
		if (defaultView != null)
		{
			guid = defaultView.ID;
			dropdown.Items.Add(new ListItem(defaultView.Title, defaultView.ID.ToString()));
		}
		for (int i = 0; i < views.Count; i = checked(i + 1))
		{
			SPView sPView = views[i];
			if (sPView.ID != guid && !sPView.Hidden)
			{
				dropdown.Items.Add(new ListItem(sPView.Title, sPView.ID.ToString()));
			}
		}
		if (!string.IsNullOrEmpty(selectedValue) && dropdown.Items.FindByValue(selectedValue) != null)
		{
			dropdown.SelectedValue = selectedValue;
		}
		else if (!string.IsNullOrEmpty(selectedText))
		{
			ListItem listItem = dropdown.Items.FindByText(selectedText);
			if (listItem != null)
			{
				dropdown.SelectedValue = listItem.Value;
			}
		}
	}

	internal static string GetAsAbsoluteUrl(string url)
	{
		return GetAsAbsoluteUrl(url, SPContext.Current.Site);
	}

	internal static string GetAsAbsoluteUrl(string url, SPSite parentSite)
	{
		string result = url;
		Uri result2 = null;
		if (!Uri.TryCreate(url, UriKind.Absolute, out result2))
		{
			result = parentSite.MakeFullUrl(url);
		}
		return result;
	}

	internal static string GetSourceUrl(Page page)
	{
		HttpRequest httpRequest = null;
		try
		{
			httpRequest = page.Request;
		}
		catch (HttpException)
		{
			httpRequest = null;
		}
		string text = string.Empty;
		if (httpRequest != null)
		{
			text = SPAlternateUrl.ContextUri.OriginalString;
			SPWebPartManager sPWebPartManager = ((page != null) ? (WebPartManager.GetCurrentWebPartManager(page) as SPWebPartManager) : null);
			if (sPWebPartManager != null && !text.ToUpperInvariant().Contains("DISPLAYMODE=DESIGN"))
			{
				WebPartDisplayMode displayMode = sPWebPartManager.GetDisplayMode();
				if (displayMode != null && displayMode.AllowPageDesign)
				{
					text = ((!text.Contains("?")) ? (text + "?DisplayMode=Design") : (text + "&DisplayMode=Design"));
				}
			}
		}
		return text;
	}

	internal static void GetInfoFromListUrl(string listUrl, out SPFieldCollection allFields, out SPViewCollection allViews, out SPList list)
	{
		allFields = null;
		allViews = null;
		list = null;
		bool catchAccessDeniedException = SPSecurity.CatchAccessDeniedException;
		try
		{
			using SPSite sPSite = new SPSite(GetAsAbsoluteUrl(SPHttpUtility.UrlPathDecode(listUrl, allowHashParameter: false)));
			using SPWeb sPWeb = sPSite.OpenWeb();
			SPSecurity.CatchAccessDeniedException = false;
			list = sPWeb.GetList(listUrl);
			if (list == null)
			{
				list = sPWeb.GetListFromWebPartPageUrl(listUrl);
			}
			if (list != null)
			{
				allFields = list.Fields;
				allViews = list.Views;
			}
		}
		catch (UriFormatException)
		{
			allFields = null;
			allViews = null;
			list = null;
			throw;
		}
		catch (SPException)
		{
			allFields = null;
			allViews = null;
			list = null;
			throw;
		}
		catch (FileNotFoundException)
		{
			allFields = null;
			allViews = null;
			list = null;
			throw;
		}
		catch (ArgumentException)
		{
			allFields = null;
			allViews = null;
			list = null;
			throw;
		}
		catch (UnauthorizedAccessException)
		{
			allFields = null;
			allViews = null;
			list = null;
			throw;
		}
		finally
		{
			SPSecurity.CatchAccessDeniedException = catchAccessDeniedException;
		}
	}

	internal static double getIcon(double currentValue, double goal, double warning, bool lowerValuesAreBetter)
	{
		if (double.IsNaN(currentValue) || double.IsInfinity(currentValue))
		{
			return lowerValuesAreBetter ? 1 : (-1);
		}
		if (lowerValuesAreBetter)
		{
			if (currentValue <= goal)
			{
				return 1.0;
			}
			if (currentValue > warning)
			{
				return -1.0;
			}
			return 0.0;
		}
		if (currentValue >= goal)
		{
			return 1.0;
		}
		if (currentValue < warning)
		{
			return -1.0;
		}
		return 0.0;
	}

	internal static double getIconFromStatus(double status)
	{
		if (status >= 0.3333)
		{
			return 1.0;
		}
		if (status < -0.3333)
		{
			return -1.0;
		}
		return 0.0;
	}

	private static string readValue(XmlTextReader xmlReader)
	{
		if (xmlReader.Read() && xmlReader.NodeType == XmlNodeType.Text)
		{
			return xmlReader.Value;
		}
		return null;
	}

	internal static void OpenConnectionAndCube(KPIConsts.ODCData connectionInfo, out AdomdConnection asConnection, out CubeDef cube)
	{
		OpenConnectionAndCube(connectionInfo, out asConnection, out cube, remapSsoCredsExceptions: true);
	}

	internal static void OpenConnectionAndCube(KPIConsts.ODCData connectionInfo, out AdomdConnection asConnection, out CubeDef cube, bool remapSsoCredsExceptions)
	{
		WindowsAuthenticatorBI windowsAuthenticatorBI = new WindowsAuthenticatorBI(new KPIAuthWork());
		switch (connectionInfo.CredentialsMethod)
		{
		case "None":
			try
			{
				asConnection = (AdomdConnection)windowsAuthenticatorBI.ExecuteAfterConstrainedDelegation(new object[1] { connectionInfo });
			}
			catch (ArgumentException ex8)
			{
				ULS.SendTraceTag(930115699u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Failed on constrained delegation.  Exception: {0}", ex8.ToString());
				throw new ArgumentException(ex8.Message);
			}
			catch (Exception ex9)
			{
				ULS.SendTraceTag(930115700u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Failed to get current thread identity.  Delegation might not be turned on.  Exception: {0}", ex9.ToString());
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_CredentialNone_CannotRevertToSelf_Error_Text));
			}
			break;
		case "Integrated":
			try
			{
				asConnection = (AdomdConnection)windowsAuthenticatorBI.ExecuteAfterConstrainedDelegation(new object[1] { connectionInfo });
			}
			catch (ArgumentException ex10)
			{
				ULS.SendTraceTag(930115701u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Failed on constrained delegation.  Exception: {0}", ex10.ToString());
				throw new ArgumentException(ex10.Message);
			}
			catch (Exception ex11)
			{
				ULS.SendTraceTag(930115702u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Failed to get current thread identity.  Delegation might not be turned on.  Exception: {0}", ex11.ToString());
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_CredentialNone_CannotRevertToSelf_Error_Text));
			}
			break;
		case "Stored":
		{
			ITargetApplicationDefinition targetApplicationDefinition = null;
			ISecureStoreProvider secureStoreProvider;
			try
			{
				secureStoreProvider = SecureStoreProviderFactory.Create();
			}
			catch (NotSupportedException ex)
			{
				ULS.SendTraceTag(930115703u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Failed to get the SSO Provider.  Exception: {0}", ex.ToString());
				throw new ArgumentException(ex.Message);
			}
			catch (ArgumentException ex2)
			{
				ULS.SendTraceTag(930115704u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Failed to get the SSO Provider.  Exception: {0}", ex2.ToString());
				throw new ArgumentException(ex2.Message);
			}
			try
			{
				asConnection = (AdomdConnection)windowsAuthenticatorBI.ExecuteAfterLogonUser(new object[1] { connectionInfo }, secureStoreProvider, connectionInfo.SSOID, useSensitiveSsoCreds: false);
			}
			catch (ArgumentException ex3)
			{
				ULS.SendExceptionTag(943024760u, ULSCat.msoulscat_SPS_BusinessData, ex3, "Failed on SSO");
				throw new ArgumentException(ex3.Message);
			}
			catch (FormatException ex4)
			{
				ULS.SendExceptionTag(929593717u, ULSCat.msoulscat_SPS_BusinessData, ex4, "Data returned by SSO is not correct.");
				throw new ArgumentException(ex4.Message);
			}
			catch (Exception ex5)
			{
				SecureStoreCredentialsNotFoundException ex6 = ex5 as SecureStoreCredentialsNotFoundException;
				AuthenticationException ex7 = ex5 as AuthenticationException;
				if (ex6 != null || ex7 != null)
				{
					if (secureStoreProvider is ISecureStoreProviderExtended secureStoreProviderExtended)
					{
						targetApplicationDefinition = secureStoreProviderExtended.GetTargetApplication(connectionInfo.SSOID);
					}
					if (ex6 != null && remapSsoCredsExceptions && targetApplicationDefinition != null)
					{
						ULS.SendExceptionTag(943024761u, ULSCat.msoulscat_SPS_BusinessData, ex6, "Getting SSO_E_CREDS_NOT_FOUND.");
						if (targetApplicationDefinition.Type == TargetApplicationType.Individual || targetApplicationDefinition.Type == TargetApplicationType.IndividualWithTicketing)
						{
							throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_CredentialStored_SSO_E_CREDS_NOT_FOUND_Error_Text), ex6);
						}
						throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_CredentialStored_SSO_GENERIC_Error_Text));
					}
					if (ex7 != null)
					{
						ULS.SendExceptionTag(929593718u, ULSCat.msoulscat_SPS_BusinessData, ex5, "Cannot impersonate to the user.");
						SecureStoreCredentialsNotFoundException innerException = new SecureStoreCredentialsNotFoundException(ex5.Message, connectionInfo.SSOID, targetApplicationDefinition.CredentialManagementUrl);
						throw new ArgumentException(ex5.Message, innerException);
					}
					throw;
				}
				if (ex5 is SecureStoreServiceException)
				{
					string message = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_TargetApplicationNotFound_Text), new object[1] { connectionInfo.SSOID });
					throw new ArgumentException(message, ex5);
				}
				throw;
			}
			break;
		}
		default:
			ULS.SendTraceTag(930115889u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Why is the credentials method type not recognized!  Method Type: {0}", connectionInfo.CredentialsMethod);
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_KPIAuthGeneric_Error_Text));
		}
		try
		{
			cube = asConnection.Cubes[connectionInfo.Cube];
		}
		catch (AdomdErrorResponseException ex12)
		{
			asConnection.Close();
			ULS.SendTraceTag(930115890u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Cannot connect to cube {0}.  Exception: {1}", connectionInfo.Cube, ex12.ToString());
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_CubeNotFound_AsKpiError_Text));
		}
		catch (ArgumentException ex13)
		{
			asConnection.Close();
			ULS.SendTraceTag(930115891u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Cannot connect to cube {0}.  Exception: {1}", connectionInfo.Cube, ex13.ToString());
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_CubeNotFound_AsKpiError_Text));
		}
		cube = asConnection.Cubes[connectionInfo.Cube];
	}

	internal static void PopulateSetOfKPIForFiltering(SPList kpiList, DropDownList kpisDropDown)
	{
		kpisDropDown.Items.Add(new ListItem(string.Empty));
		foreach (Kpi kpi in KpiFactory.GetKpis(kpiList))
		{
			if (kpi.SupportsFiltering)
			{
				kpisDropDown.Items.Add(new ListItem(kpi.Title, kpi.ListItem.ID.ToString(CultureInfo.InvariantCulture)));
			}
		}
		if (kpisDropDown.Items.Count == 2 && kpisDropDown.SelectedIndex != 1)
		{
			kpisDropDown.SelectedIndex = 1;
		}
	}

	internal static void PopulateDimensionColumnDropdown(SPListItem kpi, DropDownList dimensionsDropDown)
	{
		SPContentTypeId sPContentTypeId = (SPContentTypeId)kpi["ContentTypeId"];
		SPContentTypeId id = new SPContentTypeId("0x00A7470EADF4194e2e9ED1031B61DA088402");
		SPContentTypeId id2 = new SPContentTypeId("0x00A7470EADF4194e2e9ED1031B61DA088404");
		if (sPContentTypeId.IsChildOf(id))
		{
			PopulateSPDimension(kpi, dimensionsDropDown);
		}
		else if (sPContentTypeId.IsChildOf(id2))
		{
			PopulateASDimension(kpi, dimensionsDropDown);
		}
		if (dimensionsDropDown.Items.Count == 2 && dimensionsDropDown.SelectedIndex != 1)
		{
			dimensionsDropDown.SelectedIndex = 1;
		}
	}

	internal static void PopulateHierarchiesDropdown(Dimension dim, DropDownList hierarchiesDropDown)
	{
		hierarchiesDropDown.Items.Add(new ListItem(string.Empty));
		HierarchyCollection.Enumerator enumerator = dim.Hierarchies.GetEnumerator();
		while (enumerator.MoveNext())
		{
			Hierarchy current = enumerator.Current;
			hierarchiesDropDown.Items.Add(new ListItem(current.Caption, current.Name));
		}
		if (hierarchiesDropDown.Items.Count == 2 && hierarchiesDropDown.SelectedIndex != 1)
		{
			hierarchiesDropDown.SelectedIndex = 1;
		}
	}

	private static void PopulateASDimension(SPListItem kpi, DropDownList dimensionsDropDown)
	{
		CubeDef cube;
		try
		{
			OpenConnectionAndCube(GetODCData(GetUrlFromProperty(kpi, new Guid("A9EA6E2D-BC5C-4ccc-BAD8-8DDFE519710F"))), out var _, out cube);
		}
		catch
		{
			AdomdConnection asConnection = null;
			cube = null;
		}
		if (!(cube != null))
		{
			return;
		}
		DimensionCollection.Enumerator enumerator = cube.Dimensions.GetEnumerator();
		while (enumerator.MoveNext())
		{
			Dimension current = enumerator.Current;
			if (current.DimensionType != DimensionTypeEnum.Measure)
			{
				dimensionsDropDown.Items.Add(new ListItem(current.Caption, current.Name));
			}
		}
	}

	private static void PopulateSPDimension(SPListItem kpi, DropDownList dimensionsDropDown)
	{
		string text = string.Empty;
		try
		{
			text = GetUrlFromProperty(kpi, new Guid("A9EA6E2D-BC5C-4ccc-BAD8-8DDFE519710F"));
			using SPSite sPSite = new SPSite(text);
			using SPWeb sPWeb = sPSite.OpenWeb();
			SPList list = sPWeb.GetList(text);
			DashboardHelper.PopulateFieldDropDown(dimensionsDropDown, Guid.Empty, list);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(930115892u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "There is an error trying to get the list for the KPI.  ListUrl: {0}.  Exception: {1}", text, ex.ToString());
		}
	}

	private static void LogEcsStatus(Status[] status)
	{
		if (status != null)
		{
			ULS.SendTraceTag(946108526u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Call to Excel Service returned {0} status values", status.Length);
			for (int i = 0; i < status.Length; i = checked(i + 1))
			{
				Status status2 = status[i];
				ULS.SendTraceTag(946108527u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "[{0}] Severity: \"{1}\" Name: \"{2}\" Message: \"{3}\"", i, status2.Severity, status2.Name, status2.Message);
			}
		}
	}

	internal static void RegisterWebForClosingOnSessionEnd(SPWeb web)
	{
		HttpContext current = HttpContext.Current;
		if (current == null)
		{
			ULS.SendTraceTag(959996978u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "SharePoint KPI cannot register an SPWeb for automatic closing because there is no HttpContext. If this KPI instance is used programmatically without a call to IDisposable.Dispose then the SPRequest for this SPWeb may not be released and will cause additional warnings.");
			return;
		}
		Dictionary<Guid, SPWeb> dictionary = current.Items["KpiWebsToClose"] as Dictionary<Guid, SPWeb>;
		if (dictionary == null)
		{
			dictionary = new Dictionary<Guid, SPWeb>();
			current.Items["KpiWebsToClose"] = dictionary;
		}
		if (!dictionary.ContainsKey(web.ID))
		{
			dictionary.Add(web.ID, web);
		}
	}

	internal static void UnRegisterWebForClosingOnSessionEnd(SPWeb web)
	{
		HttpContext current = HttpContext.Current;
		if (current != null && current.Items["KpiWebsToClose"] is Dictionary<Guid, SPWeb> dictionary && dictionary.ContainsKey(web.ID))
		{
			dictionary.Remove(web.ID);
		}
	}
}
