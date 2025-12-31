using System;
using System.Globalization;
using System.Text;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Administration;

internal class SchemaUtilities
{
	internal enum SchemaPageType
	{
		ManagedProperties,
		CrawledPropertyCategories,
		CrawledProperties,
		EditCategory,
		AddManagedProperty,
		EditManagedProperty,
		EditCrawledProperty
	}

	internal const string PropertyName = "PropertyName";

	internal const string PropertyId = "PropertyId";

	internal const string PropertyUrl = "PropertyUrl";

	internal const string Type = "Type";

	internal const string MultiValued = "MultiValued";

	internal const string Queryable = "Queryable";

	internal const string Searchable = "Searchable";

	internal const string Retrievable = "Retrievable";

	internal const string Refinable = "Refinable";

	internal const string Sortable = "Sortable";

	internal const string SafeForAnonymous = "SafeForAnonymous";

	internal const string Mappings = "Mappings";

	internal const string Aliases = "Aliases";

	internal const string Implicit = "Implicit";

	internal const int MaxManagedPropertyNameLength = 64;

	private const string IndicatorForNo = "-";

	private const string NameNotFound = " ";

	internal static string GetAsFriendlyName(ManagedDataType type)
	{
		return type switch
		{
			ManagedDataType.Text => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_NameAndType_Type_Text_Label), 
			ManagedDataType.Integer => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_NameAndType_Type_Integer_Label), 
			ManagedDataType.Decimal => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_NameAndType_Type_Decimal_Label), 
			ManagedDataType.DateTime => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_NameAndType_Type_DateAndTime_Label), 
			ManagedDataType.YesNo => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_NameAndType_Type_YesNo_Label), 
			ManagedDataType.Binary => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_NameAndType_Type_BinaryData_Label), 
			ManagedDataType.Double => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_NameAndType_Type_Double_Label), 
			_ => throw new ArgumentException(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Exception_Schema_cs0)), 
		};
	}

	internal static string GetAsString(Mapping mapping)
	{
		return GetAsString(mapping.CrawledPropset, mapping.CrawledPropertyName);
	}

	internal static string GetAsString(CrawledProperty property)
	{
		return GetAsString(property.Propset, property.Name);
	}

	internal static string GetAsString(CrawledPropertyInfo property)
	{
		return GetAsString(property.Propset, property.Name);
	}

	private static string GetAsString(Guid propset, string name)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(propset.ToString("D"));
		stringBuilder.Append(';');
		stringBuilder.Append(name);
		return stringBuilder.ToString();
	}

	internal static Mapping CreateMappingFromString(string s)
	{
		DecodeProperty(s, out var propset, out var propertyName);
		Mapping mapping = new Mapping();
		mapping.CrawledPropset = propset;
		mapping.CrawledPropertyName = propertyName;
		mapping.ManagedPid = -1;
		return mapping;
	}

	internal static MappingInfo CreateMappingInfoFromString(string s)
	{
		DecodeProperty(s, out var propset, out var propertyName);
		return new MappingInfo(propset, propertyName, -1);
	}

	private static void DecodeProperty(string s, out Guid propset, out string propertyName)
	{
		int num = s.IndexOf(';');
		propset = new Guid(s.Substring(0, num));
		propertyName = s.Substring(num + 1);
	}

	internal static string CreateCrawledPropertyParameters(CrawledProperty property)
	{
		return CreateCrawledPropertyParameters(property.Name, property.Propset);
	}

	internal static string CreateCrawledPropertyParameters(CrawledPropertyInfo property)
	{
		return CreateCrawledPropertyParameters(property.Name, property.Propset);
	}

	private static string CreateCrawledPropertyParameters(string name, Guid propset)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("property=");
		stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(name));
		stringBuilder.Append("&propertyset=");
		stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(propset.ToString("D")));
		return stringBuilder.ToString();
	}

	internal static string GetAsFriendlyName(bool yesNo)
	{
		return Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(yesNo ? LocStringId.ManagedPropertyList_Yes_Text : LocStringId.ManagedPropertyList_No_Text);
	}

	internal static string GetAsFriendlyName(bool flagActive, string name)
	{
		if (flagActive)
		{
			return name switch
			{
				"MultiValued" => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedPropertyList_MultiValue_Text), 
				"Queryable" => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedPropertyList_Queryable_Text), 
				"Searchable" => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedPropertyList_Searchable_Text), 
				"Retrievable" => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedPropertyList_Retrievable_Text), 
				"Refinable" => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedPropertyList_Refinable_Text), 
				"Sortable" => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedPropertyList_Sortable_Text), 
				"SafeForAnonymous" => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedPropertyList_SafeForAnonymous_Text), 
				_ => " ", 
			};
		}
		return "-";
	}

	internal static string GetAsFriendlyName(string name, ManagedDataType type)
	{
		return FormatString(LocStringId.Schema_FriendlyPropertyName_FormatText, name, GetAsFriendlyName(type));
	}

	internal static string GetAsFriendlyName(ManagedPropertyInfo property)
	{
		return FormatString(LocStringId.Schema_FriendlyPropertyName_FormatText, property.Name, GetAsFriendlyName(property.ManagedType));
	}

	internal static string GetAsFriendlyName(CrawledProperty property)
	{
		return GetAsFriendlyName(property.CategoryName, property.Name, displayFullName: false);
	}

	internal static string GetAsFriendlyName(CrawledPropertyInfo property, bool displayFullName)
	{
		return GetAsFriendlyName(property.CategoryName, property.Name, displayFullName);
	}

	private static string GetAsFriendlyName(string categoryName, string propertyName, bool displayFullName)
	{
		if (displayFullName)
		{
			return propertyName;
		}
		if (int.TryParse(propertyName, NumberStyles.Integer, CultureInfo.InvariantCulture, out var _))
		{
			return FormatString(Microsoft.Office.Server.Search.LocStringId.Schema_FriendlyNoTypePropertyName_FormatText, categoryName, propertyName);
		}
		int num = propertyName.LastIndexOf(':');
		if (num != -1 && num < propertyName.Length - 1 && propertyName.Length > 24)
		{
			return FormatString(Microsoft.Office.Server.Search.LocStringId.Schema_FriendlyNoTypePropertyName_FormatText, categoryName, propertyName.Substring(num + 1));
		}
		return propertyName;
	}

	internal static string FormatString(LocStringId locIdString, params object[] args)
	{
		return string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(locIdString), args);
	}

	internal static string FormatString(Microsoft.Office.Server.Search.LocStringId locIdString, params object[] args)
	{
		return string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(locIdString), args);
	}

	internal static void AddBreadcrumbs(BreadcrumbSection breadcrumbs, SchemaPageType page)
	{
		if (breadcrumbs == null)
		{
			return;
		}
		Breadcrumb breadcrumb = new Breadcrumb();
		breadcrumb.Label = SPHttpUtility.HtmlEncode(SPContext.Current.Web.Title);
		breadcrumb.NavigateUrl = SPContext.Current.Web.Url;
		Breadcrumb child = breadcrumb;
		breadcrumbs.Controls.Add(child);
		Breadcrumb breadcrumb2 = new Breadcrumb();
		breadcrumb2.Label = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.applications_pagetitle, CultureInfo.CurrentUICulture));
		breadcrumb2.NavigateUrl = SPContext.Current.Site.RootWeb.Url + "/applications.aspx";
		child = breadcrumb2;
		breadcrumbs.Controls.Add(child);
		Breadcrumb breadcrumb3 = new Breadcrumb();
		breadcrumb3.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchSettings_SearchAdminDashboardBreadcrumb));
		breadcrumb3.NavigateUrl = SPContext.Current.Site.RootWeb.Url + "/searchadministration.aspx";
		child = breadcrumb3;
		breadcrumbs.Controls.Add(child);
		child = new Breadcrumb();
		if (page == SchemaPageType.ManagedProperties || page == SchemaPageType.EditManagedProperty || page == SchemaPageType.AddManagedProperty)
		{
			child.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManagedProperties_SearchAdminBreadcrumb));
			if (page != SchemaPageType.ManagedProperties)
			{
				child.NavigateUrl = "listmanagedproperties.aspx";
				breadcrumbs.Controls.Add(child);
				Breadcrumb breadcrumb4 = new Breadcrumb();
				breadcrumb4.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString((page == SchemaPageType.AddManagedProperty) ? LocStringId.AddManagedProperty_SearchAdminBreadcrumb : LocStringId.EditManagedProperty_SearchAdminBreadcrumb));
				child = breadcrumb4;
			}
		}
		else
		{
			child.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.CrawledPropertyCategories_SearchAdminBreadcrumb));
			if (page != SchemaPageType.CrawledPropertyCategories)
			{
				child.NavigateUrl = "listcrawledproperties.aspx";
				breadcrumbs.Controls.Add(child);
				Breadcrumb breadcrumb5 = new Breadcrumb();
				breadcrumb5.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(page switch
				{
					SchemaPageType.EditCategory => LocStringId.EditCategory_SearchAdminBreadcrumb, 
					SchemaPageType.CrawledProperties => LocStringId.CrawledProperties_SearchAdminBreadcrumb, 
					_ => LocStringId.EditCrawledProperty_SearchAdminBreadcrumb, 
				}));
				child = breadcrumb5;
			}
		}
		breadcrumbs.Controls.Add(child);
	}

	internal static string GetValidManagedPropertyName(string name)
	{
		if (name.Length <= 64)
		{
			return name;
		}
		return name.Remove(64);
	}
}
