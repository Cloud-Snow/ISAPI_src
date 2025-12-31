using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Extended.Administration.Common;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Search.Extended.Administration;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Extended.Administration.Facade;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
internal class ManagedPropertyHelper : Microsoft.Office.Server.Search.Extended.Administration.Facade.CentralAdminOMHelperBase
{
	private int _searchState;

	private string _appID = "";

	public int SearchState => _searchState;

	public ManagedPropertyHelper(Guid appId)
		: base(appId)
	{
		_appID = appId.ToString();
		GetSchemaContext();
	}

	public DataView ManagedPropertyList(string filterExpression, int offset, int pageSize, string sortExpression, bool fromPopUp, ref int totalRecords)
	{
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		DataView dataView = null;
		_searchState = 0;
		AddColumn(dataTable, "title", Type.GetType("System.String"));
		AddColumn(dataTable, "titleEncoded", Type.GetType("System.String"));
		AddColumn(dataTable, "appid", Type.GetType("System.String"));
		AddColumn(dataTable, "type", Type.GetType("System.String"));
		AddColumn(dataTable, "sortable", Type.GetType("System.String"));
		AddColumn(dataTable, "query", Type.GetType("System.String"));
		AddColumn(dataTable, "refiner", Type.GetType("System.String"));
		AddColumn(dataTable, "crawled", Type.GetType("System.String"));
		AddColumn(dataTable, "allowDelete", Type.GetType("System.Boolean"));
		ManagedPropertyCollection allManagedProperties = _schemaContext.Schema.AllManagedProperties;
		foreach (ManagedProperty item in allManagedProperties)
		{
			if (fromPopUp)
			{
				if (!item.MappingDisallowed)
				{
					AddRow(dataTable, item.Name, SPHttpUtility.UrlKeyValueEncode(item.Name), SPHttpUtility.UrlKeyValueEncode(_appID), item.Type, item.SortableType, item.Queryable, item.RefinementEnabled, GetMappingstoCrawledProperties(item.GetCrawledPropertyMappings()), item.DeleteDisallowed);
				}
			}
			else
			{
				AddRow(dataTable, item.Name, SPHttpUtility.UrlKeyValueEncode(item.Name), SPHttpUtility.UrlKeyValueEncode(_appID), item.Type, item.SortableType, item.Queryable, item.RefinementEnabled, GetMappingstoCrawledProperties(item.GetCrawledPropertyMappings()), item.DeleteDisallowed);
			}
		}
		try
		{
			DataRow[] array = dataTable.Select(filterExpression, sortExpression);
			totalRecords = array.Length;
			DataTable dataTable2 = dataTable.Clone();
			int num = Math.Min(offset + pageSize, array.Length);
			for (int i = offset; i < num; i++)
			{
				DataRow row = array[i];
				dataTable2.ImportRow(row);
			}
			dataView = new DataView(dataTable2);
			_searchState = 1;
			return dataView;
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1684813930u, ULSCat.msoulscat_SEARCH_Admin, ex, "search filter failed on filter: " + filterExpression);
			_searchState = 2;
			throw;
		}
	}

	private string GetMappingstoCrawledProperties(CrawledPropertyMapping mappings)
	{
		StringBuilder stringBuilder = new StringBuilder();
		for (int i = 0; i < mappings.Count; i++)
		{
			if (i > 0)
			{
				stringBuilder.AppendFormat(", ");
			}
			if (mappings[i].IsNameEnum)
			{
				stringBuilder.AppendFormat("<a href=\"EditCrawledProperty.aspx?appid={0}&k={1}&propSet={2}&p={3}&v={4}\">{6}:{7}({5})</a>", SPHttpUtility.UrlKeyValueEncode(_appID), SPHttpUtility.UrlKeyValueEncode(mappings[i].CategoryName), SPHttpUtility.UrlKeyValueEncode(mappings[i].Propset.ToString()), SPHttpUtility.UrlKeyValueEncode(mappings[i].Name), SPHttpUtility.UrlKeyValueEncode(mappings[i].VariantType), Microsoft.Office.Server.Search.Extended.Administration.Facade.CrawledPropertiesHelper.VariantTypeToString(mappings[i].VariantType), SPHttpUtility.HtmlEncode(mappings[i].CategoryName), SPHttpUtility.HtmlEncode(mappings[i].Name));
			}
			else
			{
				stringBuilder.AppendFormat("<a href=\"EditCrawledProperty.aspx?appid={0}&k={1}&propSet={2}&p={3}&v={4}\">{6}({5})</a>", SPHttpUtility.UrlKeyValueEncode(_appID), SPHttpUtility.UrlKeyValueEncode(mappings[i].CategoryName), SPHttpUtility.UrlKeyValueEncode(mappings[i].Propset.ToString()), SPHttpUtility.UrlKeyValueEncode(mappings[i].Name), SPHttpUtility.UrlKeyValueEncode(mappings[i].VariantType), Microsoft.Office.Server.Search.Extended.Administration.Facade.CrawledPropertiesHelper.VariantTypeToString(mappings[i].VariantType), SPHttpUtility.HtmlEncode(mappings[i].Name));
			}
		}
		return stringBuilder.ToString();
	}

	private static void AddRow(DataTable vtable, string title, string titleEncoded, string appid, ManagedType propertyType, ManagedPropertySortableType sortable, bool queryable, bool refinementEnabled, string crawled, bool deleteDisallowed)
	{
		DataRow dataRow = vtable.NewRow();
		dataRow["title"] = title;
		dataRow["titleEncoded"] = titleEncoded;
		dataRow["appid"] = appid;
		dataRow["type"] = GetManagedTypeLocalized(propertyType);
		dataRow["sortable"] = GetSortableLocalized(sortable);
		dataRow["query"] = Microsoft.Office.Server.Search.Extended.Administration.Facade.CentralAdminOMHelperBase.GetYesNoLocalized(queryable);
		dataRow["refiner"] = Microsoft.Office.Server.Search.Extended.Administration.Facade.CentralAdminOMHelperBase.GetYesNoLocalized(refinementEnabled);
		dataRow["crawled"] = crawled;
		dataRow["allowDelete"] = !deleteDisallowed;
		vtable.Rows.Add(dataRow);
	}

	private static void AddColumn(DataTable vtable, string vname, Type vtype)
	{
		DataColumn dataColumn = new DataColumn();
		dataColumn.DataType = vtype;
		dataColumn.ColumnName = vname;
		vtable.Columns.Add(dataColumn);
	}

	private static string GetManagedTypeLocalized(ManagedType propertyType)
	{
		string result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_ManagedProperty_Type_Text);
		switch ((int)propertyType)
		{
		case 1:
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_ManagedProperty_Type_Text);
			break;
		case 2:
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_ManagedProperty_Type_Integer);
			break;
		case 3:
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_ManagedProperty_Type_Boolean);
			break;
		case 4:
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_ManagedProperty_Type_Float);
			break;
		case 5:
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_ManagedProperty_Type_Decimal);
			break;
		case 6:
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_ManagedProperty_Type_Datetime);
			break;
		}
		return result;
	}

	private static string GetSortableLocalized(ManagedPropertySortableType sortableType)
	{
		string result = SPResource.GetString("No");
		switch (sortableType)
		{
		case ManagedPropertySortableType.SortableEnabled:
			result = SPResource.GetString("Yes");
			break;
		case ManagedPropertySortableType.SortableDisabled:
			result = SPResource.GetString("No");
			break;
		}
		return result;
	}

	public object GetManagedProperty(string managedPropertyName)
	{
		try
		{
			ManagedPropertyCollection allManagedProperties = _schemaContext.Schema.AllManagedProperties;
			ManagedProperty managedProperty = allManagedProperties[managedPropertyName];
			if (managedProperty == null)
			{
				return null;
			}
			SingleManagedProperty singleManagedProperty = new SingleManagedProperty(managedPropertyName);
			singleManagedProperty.Description = managedProperty.Description;
			singleManagedProperty.PropertyType = (int)managedProperty.Type;
			singleManagedProperty.IncludeValues = managedProperty.MergeCrawledProperties;
			singleManagedProperty.AttachCPList(GetCrawledProperties(managedProperty.GetCrawledPropertyMappings()));
			singleManagedProperty.Sortable = managedProperty.SortableType == ManagedPropertySortableType.SortableEnabled;
			singleManagedProperty.Queryable = managedProperty.Queryable;
			singleManagedProperty.RefinementEnabled = managedProperty.RefinementEnabled;
			singleManagedProperty.RefinementDeep = GetRefinementDeep(managedProperty);
			singleManagedProperty.FullTextIndexMapping = GetFullTextIndexMapping(managedPropertyName);
			singleManagedProperty.StemmingEnabled = managedProperty.StemmingEnabled;
			singleManagedProperty.ResultType = GetSummaryTypeInt(managedProperty.SummaryType);
			singleManagedProperty.MappingDisallowed = managedProperty.MappingDisallowed;
			return singleManagedProperty;
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1684813931u, ULSCat.msoulscat_SEARCH_Admin, ex);
			throw;
		}
	}

	private static bool GetRefinementDeep(ManagedProperty objManagedProperty)
	{
		if (objManagedProperty.RefinementEnabled)
		{
			RefinerConfiguration refinerConfiguration = objManagedProperty.GetRefinerConfiguration();
			return refinerConfiguration.RefinementType == DeepRefinementType.DeepRefinementEnabled;
		}
		return false;
	}

	private static int GetSummaryTypeInt(SummaryType summaryType)
	{
		int result = 0;
		switch (summaryType)
		{
		case SummaryType.Disabled:
			result = 0;
			break;
		case SummaryType.Static:
			result = 1;
			break;
		case SummaryType.Dynamic:
			result = 2;
			break;
		}
		return result;
	}

	public ManagedProperty GetSingleManagedProperty(string managedPropertyName)
	{
		if (!_schemaContext.Schema.AllManagedProperties.Contains(managedPropertyName))
		{
			return null;
		}
		return _schemaContext.Schema.AllManagedProperties[managedPropertyName];
	}

	private List<string> GetCrawledProperties(CrawledPropertyMapping mappings)
	{
		List<string> list = new List<string>();
		foreach (Microsoft.SharePoint.Search.Extended.Administration.Schema.CrawledProperty mapping in mappings)
		{
			string text = Microsoft.Office.Server.Search.Extended.Administration.Facade.CrawledPropertiesHelper.VariantTypeToString(mapping.VariantType);
			string text2 = (mapping.IsNameEnum ? (mapping.CategoryName + ":" + mapping.Name) : mapping.Name) + "(" + text + ")";
			string text3 = string.Format(CultureInfo.InvariantCulture, "{0}&k={1}&propSet={2}&p={3}&v={4}", SPHttpUtility.UrlKeyValueEncode(_appID), SPHttpUtility.UrlKeyValueEncode(mapping.CategoryName), SPHttpUtility.UrlKeyValueEncode(mapping.Propset.ToString()), SPHttpUtility.UrlKeyValueEncode(mapping.Name), SPHttpUtility.UrlKeyValueEncode(mapping.VariantType));
			string item = string.Format(CultureInfo.InvariantCulture, "{0};{1}", new object[2] { text2, text3 });
			list.Add(item);
		}
		return list;
	}

	public bool SaveManagedProperty(Mode AddNew, string ManagedPropertyName, string ManagedPropertyDesc, string TypeString, bool IncludeValues, List<string> toCPList, bool Sortable, bool Queryable, bool RefinementEnabled, bool RefinementDeep, int FullTextIndexMapping, bool StemmingEnabled, int ResultType)
	{
		try
		{
			ManagedPropertyCollection allManagedProperties = _schemaContext.Schema.AllManagedProperties;
			ManagedProperty managedProperty = null;
			ManagedPropertySortableType sortableType = ManagedPropertySortableType.SortableDisabled;
			ManagedType managedType = (ManagedType)Convert.ToInt32(TypeString, CultureInfo.InvariantCulture);
			switch (Sortable)
			{
			case true:
				sortableType = ManagedPropertySortableType.SortableEnabled;
				break;
			case false:
				sortableType = ManagedPropertySortableType.SortableDisabled;
				break;
			}
			switch (AddNew)
			{
			case Mode.Add:
				managedProperty = allManagedProperties.Create(ManagedPropertyName, ManagedPropertyDesc, managedType, Queryable, sortableType, StemmingEnabled, (SummaryType)ResultType, mappingDisallowed: false, deleteDisallowed: false);
				if (managedProperty == null)
				{
					return false;
				}
				break;
			case Mode.Edit:
				managedProperty = allManagedProperties[ManagedPropertyName];
				if (managedProperty == null)
				{
					return false;
				}
				managedProperty.Description = ManagedPropertyDesc;
				managedProperty.Queryable = Queryable;
				managedProperty.SortableType = sortableType;
				managedProperty.StemmingEnabled = StemmingEnabled;
				break;
			}
			managedProperty.MergeCrawledProperties = IncludeValues;
			if (!managedProperty.MappingDisallowed)
			{
				SaveCrawledPropertyMappings(_schemaContext, managedProperty, toCPList);
			}
			managedProperty.RefinementEnabled = RefinementEnabled;
			if (RefinementEnabled)
			{
				managedProperty.Update();
				managedProperty = allManagedProperties[ManagedPropertyName];
				if (managedProperty == null)
				{
					return false;
				}
				RefinerConfiguration refinerConfiguration = managedProperty.GetRefinerConfiguration();
				refinerConfiguration.RefinementType = (RefinementDeep ? DeepRefinementType.DeepRefinementEnabled : DeepRefinementType.DeepRefinementDisabled);
				managedProperty.SetRefinerConfiguration(refinerConfiguration);
			}
			if (managedType == ManagedType.Text)
			{
				SaveFullTextIndexMapping(managedProperty, FullTextIndexMapping);
			}
			managedProperty.Update();
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1684813932u, ULSCat.msoulscat_SEARCH_Admin, ex, "Update ManageProperty failed");
			throw;
		}
		return true;
	}

	public bool DeleteManagedProperty(string ManagedPropertyName)
	{
		ManagedPropertyCollection allManagedProperties = _schemaContext.Schema.AllManagedProperties;
		ManagedProperty managedProperty = allManagedProperties[ManagedPropertyName];
		managedProperty.Delete();
		return true;
	}

	internal static List<string> GetAllFullTextIndexMappingsForLevel(FullTextIndex fullTextIndex, FullTextIndexImportanceLevel level)
	{
		IEnumerator<ManagedProperty> enumerator = fullTextIndex.GetMappingsForLevel((int)level).GetEnumerator();
		List<string> list = new List<string>();
		while (enumerator.MoveNext())
		{
			list.Add(enumerator.Current.Name);
		}
		return list;
	}

	private FullTextIndex GetDefaultFullTextIndex()
	{
		FullTextIndexCollection allFullTextIndecies = _schemaContext.Schema.AllFullTextIndecies;
		FullTextIndex result = null;
		foreach (FullTextIndex item in allFullTextIndecies)
		{
			if (item.isDefault)
			{
				result = item;
				break;
			}
		}
		return result;
	}

	public static Dictionary<string, int> GetResultType()
	{
		Dictionary<string, int> dictionary = new Dictionary<string, int>();
		dictionary.Add("Disabled", 1);
		dictionary.Add("Static", 2);
		dictionary.Add("Dynamic", 3);
		return dictionary;
	}

	private static bool SaveCrawledPropertyMappings(SchemaContext objContext, ManagedProperty property, List<string> listCrawledProperties)
	{
		try
		{
			CrawledPropertyMapping crawledPropertyMappings = property.GetCrawledPropertyMappings();
			crawledPropertyMappings.Clear();
			foreach (string listCrawledProperty in listCrawledProperties)
			{
				string input = SPHttpUtility.UrlKeyValueDecode(listCrawledProperty);
				string[] array = Regex.Split(input, "&");
				if (array.Length == 5)
				{
					string name = Regex.Split(array[1], "=")[1];
					Guid propset = new Guid(Regex.Split(array[2], "=")[1]);
					string crawledPropertyName = Regex.Split(array[3], "=")[1];
					int variantType = Convert.ToInt32(Regex.Split(array[4], "=")[1], CultureInfo.InvariantCulture);
					crawledPropertyMappings.Add(objContext.Schema.AllCategories[name].GetCrawledProperty(propset, crawledPropertyName, variantType));
					property.SetCrawledPropertyMappings(crawledPropertyMappings);
					continue;
				}
				return false;
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1684813933u, ULSCat.msoulscat_SEARCH_Admin, ex);
			throw;
		}
		return true;
	}

	public bool RemoveMapping(string ManagedPropertyName, string CrawledPropertyName)
	{
		ManagedPropertyCollection allManagedProperties = _schemaContext.Schema.AllManagedProperties;
		ManagedProperty managedProperty = allManagedProperties[ManagedPropertyName];
		CrawledPropertyMapping crawledPropertyMappings = managedProperty.GetCrawledPropertyMappings();
		for (int i = 0; i < crawledPropertyMappings.Count; i++)
		{
			if (crawledPropertyMappings[i].Name == CrawledPropertyName)
			{
				crawledPropertyMappings.Remove(crawledPropertyMappings[i]);
				break;
			}
		}
		return true;
	}

	public void SaveFullTextIndexMapping(ManagedProperty managedProperty, int importanceLevel)
	{
		FullTextIndex defaultFullTextIndex = GetDefaultFullTextIndex();
		FullTextIndexMappingCollection fullTextIndexMappings = managedProperty.GetFullTextIndexMappings();
		IEnumerator<FullTextIndexMapping> enumerator = fullTextIndexMappings.GetEnumerator();
		while (enumerator.MoveNext())
		{
			if (enumerator.Current.ManagedProperty.Name == managedProperty.Name)
			{
				enumerator.Current.Delete();
				break;
			}
		}
		if (importanceLevel > 0)
		{
			fullTextIndexMappings.Create(defaultFullTextIndex, importanceLevel);
		}
	}

	public Dictionary<string, string> GetFullTextIndexMappingTable()
	{
		string empty = string.Empty;
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		FullTextIndex defaultFullTextIndex = GetDefaultFullTextIndex();
		for (int i = 1; i <= 7; i++)
		{
			FullTextIndexImportanceLevel level = (FullTextIndexImportanceLevel)i;
			List<string> allFullTextIndexMappingsForLevel = GetAllFullTextIndexMappingsForLevel(defaultFullTextIndex, level);
			empty = string.Empty;
			for (int j = 0; j < allFullTextIndexMappingsForLevel.Count; j++)
			{
				empty += allFullTextIndexMappingsForLevel[j];
				if (allFullTextIndexMappingsForLevel.Count > 1)
				{
					empty = empty + Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.USERCTX_SEPARATOR + " ";
				}
			}
			dictionary.Add(i.ToString(CultureInfo.InvariantCulture), empty);
		}
		return dictionary;
	}

	private int GetFullTextIndexMapping(string managedPropertyName)
	{
		int result = 0;
		FullTextIndex defaultFullTextIndex = GetDefaultFullTextIndex();
		for (int i = 1; i <= 7; i++)
		{
			FullTextIndexImportanceLevel level = (FullTextIndexImportanceLevel)i;
			List<string> allFullTextIndexMappingsForLevel = GetAllFullTextIndexMappingsForLevel(defaultFullTextIndex, level);
			if (allFullTextIndexMappingsForLevel.Contains(managedPropertyName))
			{
				result = i;
				break;
			}
		}
		return result;
	}
}
