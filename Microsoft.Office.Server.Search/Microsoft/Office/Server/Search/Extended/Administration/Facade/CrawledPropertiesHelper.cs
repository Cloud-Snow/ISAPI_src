using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Extended.Administration.Facade;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
internal class CrawledPropertiesHelper : Microsoft.Office.Server.Search.Extended.Administration.Facade.CrawledCategoryHelper
{
	private string _appID = "";

	internal CrawledPropertiesHelper(Guid appId)
		: base(appId)
	{
		_appID = appId.ToString();
		GetSchemaContext();
	}

	internal CrawledPropertiesHelper()
	{
	}

	internal object CrawledPropertyList(string CategoryName, string searchValue, int offset, int pageSize, ref int totalRecords)
	{
		totalRecords = offset;
		List<CrawledProperty> list = new List<CrawledProperty>();
		IEnumerator<Microsoft.SharePoint.Search.Extended.Administration.Schema.CrawledProperty> enumerator = null;
		Microsoft.SharePoint.Search.Extended.Administration.Schema.CrawledProperty crawledProperty = null;
		Category adminCrawledCategory = GetAdminCrawledCategory(CategoryName);
		if (adminCrawledCategory != null)
		{
			enumerator = adminCrawledCategory.QueryCrawledProperties(searchValue, offset, pageSize + 1).GetEnumerator();
		}
		if (enumerator == null)
		{
			return null;
		}
		string empty = string.Empty;
		string empty2 = string.Empty;
		while (enumerator.MoveNext())
		{
			if (totalRecords < pageSize + offset)
			{
				crawledProperty = enumerator.Current;
				empty2 = VariantTypeToString(crawledProperty.VariantType);
				empty = (crawledProperty.IsNameEnum ? (SPHttpUtility.HtmlEncode(crawledProperty.CategoryName) + ":" + SPHttpUtility.HtmlEncode(crawledProperty.Name)) : SPHttpUtility.HtmlEncode(crawledProperty.Name)) + "(" + empty2 + ")";
				CrawledProperty item = new CrawledProperty(SPHttpUtility.UrlKeyValueEncode(_appID), SPHttpUtility.UrlKeyValueEncode(crawledProperty.CategoryName), empty, SPHttpUtility.UrlKeyValueEncode(crawledProperty.Propset.ToString()), empty2, GetMappingsForProperty(crawledProperty), Microsoft.Office.Server.Search.Extended.Administration.Facade.CentralAdminOMHelperBase.GetYesNoLocalized(crawledProperty.IsMappedToContents), Microsoft.Office.Server.Search.Extended.Administration.Facade.CentralAdminOMHelperBase.GetYesNoLocalized(crawledProperty.IsMultiValued), crawledProperty.VariantType, SPHttpUtility.UrlKeyValueEncode(crawledProperty.Name));
				list.Add(item);
			}
			totalRecords++;
		}
		return list;
	}

	internal object CrawledPropertyListForPopUp(string CategoryName, string searchValue, int offset, int pageSize, ref int totalRecords)
	{
		totalRecords = offset;
		string empty = string.Empty;
		string empty2 = string.Empty;
		Microsoft.SharePoint.Search.Extended.Administration.Schema.CrawledProperty crawledProperty = null;
		IEnumerator<Microsoft.SharePoint.Search.Extended.Administration.Schema.CrawledProperty> enumerator = null;
		List<CrawledProperty> list = new List<CrawledProperty>();
		if (string.IsNullOrEmpty(CategoryName))
		{
			enumerator = _schemaContext.Schema.QueryCrawledProperties(searchValue, offset, pageSize + 1).GetEnumerator();
		}
		else
		{
			Category adminCrawledCategory = GetAdminCrawledCategory(CategoryName);
			if (adminCrawledCategory != null)
			{
				enumerator = adminCrawledCategory.QueryCrawledProperties(searchValue, offset, pageSize + 1).GetEnumerator();
			}
		}
		while (enumerator.MoveNext())
		{
			crawledProperty = enumerator.Current;
			if (totalRecords < pageSize + offset)
			{
				empty2 = VariantTypeToString(crawledProperty.VariantType);
				empty = (crawledProperty.IsNameEnum ? (SPHttpUtility.HtmlEncode(crawledProperty.CategoryName) + ":" + SPHttpUtility.HtmlEncode(crawledProperty.Name)) : SPHttpUtility.HtmlEncode(crawledProperty.Name)) + "(" + empty2 + ")";
				CrawledProperty item = new CrawledProperty(SPHttpUtility.UrlKeyValueEncode(_appID), SPHttpUtility.UrlKeyValueEncode(crawledProperty.CategoryName), empty, SPHttpUtility.UrlKeyValueEncode(crawledProperty.Propset.ToString()), empty2, GetMappingsForProperty(crawledProperty), Microsoft.Office.Server.Search.Extended.Administration.Facade.CentralAdminOMHelperBase.GetYesNoLocalized(crawledProperty.IsMappedToContents), Microsoft.Office.Server.Search.Extended.Administration.Facade.CentralAdminOMHelperBase.GetYesNoLocalized(crawledProperty.IsMultiValued), crawledProperty.VariantType, SPHttpUtility.UrlKeyValueEncode(crawledProperty.Name));
				list.Add(item);
			}
			totalRecords++;
		}
		return list;
	}

	private static string GetMappingsForProperty(Microsoft.SharePoint.Search.Extended.Administration.Schema.CrawledProperty property)
	{
		List<string> list = new List<string>();
		foreach (ManagedProperty mappedManagedProperty in property.GetMappedManagedProperties())
		{
			list.Add(mappedManagedProperty.Name);
		}
		return string.Join(",", list.ToArray());
	}

	internal static string VariantTypeToString(int variantType)
	{
		string result = string.Empty;
		switch (variantType)
		{
		case 11:
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_ManagedProperty_Type_Boolean);
			break;
		case 8:
		case 30:
		case 31:
		case 72:
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_ManagedProperty_Type_Text);
			break;
		case 4:
		case 5:
		case 14:
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_ManagedProperty_Type_Decimal);
			break;
		case 2:
		case 3:
		case 6:
		case 16:
		case 17:
		case 18:
		case 19:
		case 20:
		case 21:
		case 22:
		case 23:
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_ManagedProperty_Type_Integer);
			break;
		case 7:
		case 64:
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_ManagedProperty_Type_Datetime);
			break;
		}
		return result;
	}

	internal Dictionary<string, object> GetCrawledProperty(string categoryName, string propertyName, Guid propSet, int variantType)
	{
		Dictionary<string, object> dictionary = null;
		try
		{
			Microsoft.SharePoint.Search.Extended.Administration.Schema.CrawledProperty crawledProperty = null;
			if (GetAdminCrawledCategory(categoryName) != null)
			{
				crawledProperty = GetAdminCrawledCategory(categoryName).GetCrawledProperty(propSet, propertyName, variantType);
				if (crawledProperty != null)
				{
					dictionary = new Dictionary<string, object>();
					dictionary.Add("PropertyName", SPHttpUtility.HtmlEncode(crawledProperty.Name));
					dictionary.Add("CategoryName", SPHttpUtility.HtmlEncode(crawledProperty.CategoryName));
					dictionary.Add("PropSetGuid", crawledProperty.Propset);
					dictionary.Add("VariantType", crawledProperty.VariantType);
					dictionary.Add("DataType", VariantTypeToString(crawledProperty.VariantType));
					dictionary.Add("MultiValued", Microsoft.Office.Server.Search.Extended.Administration.Facade.CentralAdminOMHelperBase.GetYesNoLocalized(crawledProperty.IsMultiValued));
					dictionary.Add("IncludeValues", crawledProperty.IsMappedToContents);
					dictionary.Add("ManagedProps", null);
					IEnumerator<ManagedProperty> enumerator = crawledProperty.GetMappedManagedProperties().GetEnumerator();
					if (enumerator != null)
					{
						List<string> list = new List<string>();
						while (enumerator.MoveNext())
						{
							list.Add(enumerator.Current.Name);
						}
						dictionary["ManagedProps"] = list;
					}
				}
			}
		}
		catch (Exception ex)
		{
			if (ex is AdminException)
			{
				throw;
			}
			ULS.SendExceptionTag(1684813681u, ULSCat.msoulscat_SEARCH_Admin, ex);
			_lastError = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSADMIN_Crawled_Property_Fetch_Err_Msg) + propertyName;
			throw;
		}
		return dictionary;
	}

	internal bool SaveCrawledProperty(string categoryName, string propertyName, List<string> managedPropList, bool isMappedToConents, Guid propSet, int variantType)
	{
		try
		{
			Microsoft.SharePoint.Search.Extended.Administration.Schema.CrawledProperty crawledProperty = null;
			Category adminCrawledCategory = GetAdminCrawledCategory(categoryName);
			if (adminCrawledCategory == null)
			{
				_lastError = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSADMIN_Crawled_Category_Fetch_Err_Msg) + categoryName;
				return false;
			}
			crawledProperty = adminCrawledCategory.GetCrawledProperty(propSet, propertyName, variantType);
			if (crawledProperty == null)
			{
				_lastError = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSADMIN_Crawled_Property_Fetch_Err_Msg) + propertyName;
				return false;
			}
			crawledProperty.IsMappedToContents = isMappedToConents;
			IEnumerator<ManagedProperty> enumerator = crawledProperty.GetMappedManagedProperties().GetEnumerator();
			while (enumerator.MoveNext())
			{
				ManagedProperty current = enumerator.Current;
				CrawledPropertyMapping crawledPropertyMappings = current.GetCrawledPropertyMappings();
				Microsoft.SharePoint.Search.Extended.Administration.Schema.CrawledProperty item = null;
				foreach (Microsoft.SharePoint.Search.Extended.Administration.Schema.CrawledProperty item2 in crawledPropertyMappings)
				{
					if (string.Compare(item2.Name, crawledProperty.Name, StringComparison.OrdinalIgnoreCase) == 0 && item2.Propset.CompareTo(crawledProperty.Propset) == 0 && item2.VariantType == crawledProperty.VariantType)
					{
						item = item2;
					}
				}
				crawledPropertyMappings.Remove(item);
				current.SetCrawledPropertyMappings(crawledPropertyMappings);
			}
			foreach (string managedProp in managedPropList)
			{
				ManagedProperty current = _schemaContext.Schema.AllManagedProperties[managedProp];
				CrawledPropertyMapping crawledPropertyMappings = current.GetCrawledPropertyMappings();
				crawledPropertyMappings.Add(crawledProperty);
				current.SetCrawledPropertyMappings(crawledPropertyMappings);
			}
			crawledProperty.Update();
		}
		catch (Exception ex)
		{
			if (ex is AdminException)
			{
				throw;
			}
			ULS.SendExceptionTag(1684813682u, ULSCat.msoulscat_SEARCH_Admin, ex);
			throw;
		}
		return true;
	}
}
