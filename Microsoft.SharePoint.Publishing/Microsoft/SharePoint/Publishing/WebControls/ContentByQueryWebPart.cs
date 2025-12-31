using System;
using System.Collections;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web;
using System.Web.Caching;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using System.Xml.Serialization;
using System.Xml.XPath;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.JsonUtilities;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>A Web Part object that is used to retrieve dynamic information.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[CLSCompliant(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:ContentByQueryWebPart")]
public class ContentByQueryWebPart : CmsDataFormWebPart, INamingContainer, IWebPartVariationUpdate
{
	/// <summary>Specifies how to combine the filters.</summary>
	public enum FilterChainingOperator
	{
		/// <summary>Filter is chained using an <paramref name="And" /> operator.</summary>
		And,
		/// <summary>Filter is chained using an <paramref name="Or" /> operator.</summary>
		Or
	}

	/// <summary>Specifies the sort direction for SortBy and GroupBy Web Part properties.</summary>
	public enum SortDirection
	{
		/// <summary>Specifies an ascending sort.</summary>
		Asc,
		/// <summary>Specifies a descending sort.</summary>
		Desc
	}

	/// <summary>Specifies constants that define the filter operator for each query triplet.</summary>
	public enum FilterFieldQueryOperator
	{
		/// <summary>Specifies the “equal” query filter.</summary>
		Eq,
		/// <summary>Specifies the “not equal” query filter.</summary>
		Neq,
		/// <summary>Specifies the “greater” query filter.</summary>
		Gt,
		/// <summary>Specifies the “greater than or equal” to query filter.</summary>
		Geq,
		/// <summary>Specifies the “less than” query filter.</summary>
		Lt,
		/// <summary>Specifies the “less than or equal to” query filter.</summary>
		Leq,
		/// <summary>Specifies the “begins with” query filter.</summary>
		BeginsWith,
		/// <summary> Specifies the “contains” query filter.</summary>
		Contains,
		/// <summary />
		ContainsAny,
		/// <summary />
		ContainsAll
	}

	/// <summary>Delegate called to process data before the data is sent to the XSLT transformation.</summary>
	/// <returns>A DataTable object representing the processed data.</returns>
	/// <param name="data">A <see cref="T:System.Data.DataTable" /> object representing the data to process.</param>
	public delegate DataTable ProcessData(DataTable data);

	private struct OverrideV1CacheData
	{
		internal string queryV1;

		internal string query;

		internal string viewFields;

		internal string webs;

		internal string lists;

		internal int itemLimit;
	}

	/// <summary>Specifies the source scope of the query.</summary>
	public enum QueryScope
	{
		/// <summary>Limits the scope to the specified list.</summary>
		List,
		/// <summary>Limits the scope to the specified Web site and any child sites.</summary>
		WebAndBelow,
		/// <summary>Limits the scope to the specified site collection.</summary>
		SiteCollection
	}

	private enum Grouping
	{
		None,
		Site,
		Field,
		Audience
	}

	private struct ListCacheData
	{
		internal string listName;

		internal string listGuid;
	}

	private StringDataTableXPathNavigator navigator;

	internal int numberOfListGroups;

	private string queryOverride = "";

	private string listsOverride = "";

	private string viewFieldsOverride = "";

	private string websOverride = "";

	private string itemStyle = "";

	private string groupStyle = "";

	private bool playMediaInBrowser = true;

	private string mediaPlayerStyleSource;

	private int displayColumns = 1;

	private string contentTypeBeginsWithId = "";

	private string contentTypeName = "";

	private string webUrl = "";

	private string listGuid = "";

	private string listName = "";

	private string filterField1 = "";

	private string filterField2 = "";

	private string filterField3 = "";

	private FilterChainingOperator filter1ChainingOperator;

	private FilterChainingOperator filter2ChainingOperator;

	private FilterFieldQueryOperator filterOperator1;

	private FilterFieldQueryOperator filterOperator2;

	private FilterFieldQueryOperator filterOperator3;

	private string filterDisplayValue1 = "";

	private string filterDisplayValue2 = "";

	private string filterDisplayValue3 = "";

	private string filterValue1 = "";

	private string filterValue2 = "";

	private string filterValue3 = "";

	private string filterType1 = "";

	private string filterType2 = "";

	private string filterType3 = "";

	private bool filterIncludeChildren1;

	private bool filterIncludeChildren2;

	private bool filterIncludeChildren3;

	private bool filter1IsCustomValue;

	private bool filter2IsCustomValue;

	private bool filter3IsCustomValue;

	private string commonViewFields = "";

	private string systemViewFields = "";

	private string dataMappingViewFields = "";

	private bool feedEnabled;

	private string feedTitle = "";

	private string feedDescription = "";

	private string dataColumnRenames = "";

	private string groupBy = "";

	private string groupByFieldType = "";

	private SortDirection groupByDirection;

	private string sortBy = "";

	private string sortByFieldType = "";

	private SortDirection sortByDirection;

	private int itemLimit = 15;

	private string dataMappings;

	private string serverTemplate = "850";

	private string baseType = "";

	private bool useCopyUtil;

	private bool useCache = true;

	private bool filterByAudience;

	private bool showUntargetedItems = true;

	private bool filterByContextTerm;

	private ProcessData processDataDelegate;

	private SiteDataResults results;

	private string errorText;

	private string additionalFilterFields = "";

	private string additionalGroupAndSortFields = "";

	private Hashtable allFieldsForFilters;

	private Hashtable allFieldsForDataViewMapping;

	private ArrayList itemStyleList;

	private ArrayList allSlotNames;

	private Hashtable slotNamesOfAllItemStyles;

	private Hashtable hiddenSlotNames;

	private static Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, string> contentTypeNameFieldIdCache;

	private static int contentTypeNameFieldIdCacheLimit = 1000;

	private static Regex queryOverrideFormatV1Regex = new Regex("<\\s*ViewFields\\s*>", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.Singleline);

	private bool isQueryOverriddenToSingleListScope;

	private bool isQueryScopeForListsOverrideChecked;

	private Dictionary<string, string> correctedFieldReferences = new Dictionary<string, string>();

	private static ConcurrentDictionary<string, string> correctedGlobalFieldReferences = new ConcurrentDictionary<string, string>();

	private Hashtable addedViewFields = new Hashtable();

	private Hashtable dataMappingFieldsForXSLT = new Hashtable();

	private static Regex userRegex = new Regex("\\[Me\\]", RegexOptions.IgnoreCase | RegexOptions.Compiled);

	internal static Regex userLookupRegex = new Regex("\\[(.*?);#(.*?)\\]");

	private static Regex todayRegex = new Regex("\\[Today\\]", RegexOptions.IgnoreCase | RegexOptions.Compiled);

	private static string regexFieldId = "FieldId";

	private static string regexFieldName = "FieldName";

	private static string regexFieldType = "FieldType";

	private static string regexItemName = "ItemName";

	private static Regex fieldIdNameRegex = new Regex("^\\[[\\s]*PageFieldValue[\\s]*:(?<FieldId>.+):(?<FieldName>.+):(?<FieldType>.+)\\]$", RegexOptions.IgnoreCase | RegexOptions.Compiled);

	private static Regex queryStringRegex = new Regex("^\\[[\\s]*PageQueryString[\\s]*:(?<ItemName>.+)\\]$", RegexOptions.IgnoreCase | RegexOptions.Compiled);

	private int nodesPerColRemainder;

	private int nodesPerCol = -1;

	private int groupsPerColRemainder;

	private int groupsPerCol = -1;

	private bool hasHiddenStyleInit;

	private bool hasHiddenStyle;

	private SPList targetList;

	private SPFieldCollection targetFields;

	private ICachedListItem cachedListItem;

	private SPListItem pageListItem;

	/// <summary>Gets the default sample data that is not used by Microsoft Office SharePoint Designer 2007 when there is no real data available.</summary>
	protected override string DefaultSampleData => string.Format(CultureInfo.InvariantCulture, "<dsQueryResponse>\r\n                    <Rows>\r\n                        <Row Title=\"{0} 1\" LinkUrl=\"http://{0}1\" Group=\"{1}\" __begincolumn=\"True\" __begingroup=\"True\" />\r\n                        <Row Title=\"{0} 2\" LinkUrl=\"http://{0}2\" __begincolumn=\"False\" __begingroup=\"False\" />\r\n                        <Row Title=\"{0} 3\" LinkUrl=\"http://{0}3\" __begincolumn=\"False\" __begingroup=\"False\" />\r\n                    </Rows>\r\n                    </dsQueryResponse>", new object[2]
	{
		Resources.GetString("SlwpSampleDataItemTitle"),
		Resources.GetString("SlwpSampleDataGroupHeaderTitle")
	});

	/// <summary>Gets or sets the list field name used to filter the set of list items.</summary>
	/// <returns>The list field name used to filter the set of list items.</returns>
	[Category("CbqSpdCategoryOverride")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string QueryOverride
	{
		get
		{
			return queryOverride;
		}
		set
		{
			queryOverride = value;
			fixQueryOverrideV1Format();
		}
	}

	/// <summary>Gets or sets the list field name used to filter the set of list items.</summary>
	/// <returns>List field name used to fliter the set of list items.</returns>
	[Category("CbqSpdCategoryOverride")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string ListsOverride
	{
		get
		{
			return listsOverride;
		}
		set
		{
			listsOverride = value;
		}
	}

	/// <summary>Gets or sets the list field name used to filter the set of list items.</summary>
	/// <returns>The list field name used to filter the set of list items.</returns>
	[Category("CbqSpdCategoryOverride")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string ViewFieldsOverride
	{
		get
		{
			return viewFieldsOverride;
		}
		set
		{
			viewFieldsOverride = value;
		}
	}

	/// <summary>Gets or sets the list field name used to filter the set of list items.</summary>
	/// <returns>The list field name used to filter the set of list items.</returns>
	[Category("CbqSpdCategoryOverride")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string WebsOverride
	{
		get
		{
			return websOverride;
		}
		set
		{
			websOverride = value;
		}
	}

	public override bool IsGhosted => !isUsingCustomizedXslFiles();

	/// <summary>Gets or sets the item style.</summary>
	[Category("CategoryConfigureLayout")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string ItemStyle
	{
		get
		{
			return itemStyle;
		}
		set
		{
			itemStyle = value;
		}
	}

	/// <summary>Gets or sets the group style.</summary>
	[Category("CategoryConfigureLayout")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string GroupStyle
	{
		get
		{
			return groupStyle;
		}
		set
		{
			groupStyle = value;
		}
	}

	[Category("CategoryConfigureLayout")]
	[DefaultValue(true)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool PlayMediaInBrowser
	{
		get
		{
			return playMediaInBrowser;
		}
		set
		{
			playMediaInBrowser = value;
		}
	}

	[Category("CategoryConfigureLayout")]
	[DefaultValue(null)]
	[Personalizable(PersonalizationScope.Shared)]
	[RequiresDesignerPermission]
	[WebBrowsable(false)]
	public string MediaPlayerStyleSource
	{
		get
		{
			return mediaPlayerStyleSource;
		}
		set
		{
			mediaPlayerStyleSource = value;
		}
	}

	/// <summary>Gets or sets the number of columns that are displayed.</summary>
	/// <returns>An integer representing the number of columns that are displayed.</returns>
	[Category("CategoryConfigureLayout")]
	[DefaultValue(1)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public int DisplayColumns
	{
		get
		{
			return displayColumns;
		}
		set
		{
			if (value < 1)
			{
				displayColumns = 1;
			}
			else
			{
				displayColumns = value;
			}
		}
	}

	/// <summary>Gets or sets the content type ID.</summary>
	/// <returns>An integer representing this content type.</returns>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string ContentTypeBeginsWithId
	{
		get
		{
			return contentTypeBeginsWithId;
		}
		set
		{
			contentTypeBeginsWithId = value;
		}
	}

	/// <summary>Gets or sets the ContentTypeName property.</summary>
	/// <returns>A string representing the name of this content type.</returns>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string ContentTypeName
	{
		get
		{
			return contentTypeName;
		}
		set
		{
			contentTypeName = value;
		}
	}

	/// <summary>Gets or sets the server-relative URL of the Web site.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[ManagedLink(Fixup = true)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string WebUrl
	{
		get
		{
			return webUrl;
		}
		set
		{
			webUrl = value;
		}
	}

	/// <summary>Gets or sets the List GUID.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string ListGuid
	{
		get
		{
			return listGuid;
		}
		set
		{
			listGuid = value;
		}
	}

	/// <summary>Gets or sets the name of the list.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public override string ListName
	{
		get
		{
			return listName;
		}
		set
		{
			listName = value;
		}
	}

	/// <summary>Gets or sets the FilterField1 property value.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string FilterField1
	{
		get
		{
			return filterField1;
		}
		set
		{
			filterField1 = value;
		}
	}

	/// <summary>Gets or sets the FilterField2 property value.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string FilterField2
	{
		get
		{
			return filterField2;
		}
		set
		{
			filterField2 = value;
		}
	}

	/// <summary>Gets or sets the FilterField3 property value.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string FilterField3
	{
		get
		{
			return filterField3;
		}
		set
		{
			filterField3 = value;
		}
	}

	/// <summary>Gets or sets the filter chaining operator for the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.ContentByQueryWebPart.Filter1" /> property.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue(FilterChainingOperator.And)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public FilterChainingOperator Filter1ChainingOperator
	{
		get
		{
			return filter1ChainingOperator;
		}
		set
		{
			filter1ChainingOperator = value;
		}
	}

	/// <summary>Gets or sets the filter chaining operator for the FilterField2 property.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue(FilterChainingOperator.And)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public FilterChainingOperator Filter2ChainingOperator
	{
		get
		{
			return filter2ChainingOperator;
		}
		set
		{
			filter2ChainingOperator = value;
		}
	}

	/// <summary>Gets or sets the FilterOperator1 property value.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue(FilterFieldQueryOperator.Eq)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public FilterFieldQueryOperator FilterOperator1
	{
		get
		{
			return filterOperator1;
		}
		set
		{
			filterOperator1 = value;
		}
	}

	/// <summary>Gets or sets the FilterOperator2 property value.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue(FilterFieldQueryOperator.Eq)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public FilterFieldQueryOperator FilterOperator2
	{
		get
		{
			return filterOperator2;
		}
		set
		{
			filterOperator2 = value;
		}
	}

	/// <summary>Gets or sets the FilterOperator3 property value.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue(FilterFieldQueryOperator.Eq)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public FilterFieldQueryOperator FilterOperator3
	{
		get
		{
			return filterOperator3;
		}
		set
		{
			filterOperator3 = value;
		}
	}

	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string FilterDisplayValue1
	{
		get
		{
			return filterDisplayValue1;
		}
		set
		{
			filterDisplayValue1 = value;
		}
	}

	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string FilterDisplayValue2
	{
		get
		{
			return filterDisplayValue2;
		}
		set
		{
			filterDisplayValue2 = value;
		}
	}

	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string FilterDisplayValue3
	{
		get
		{
			return filterDisplayValue3;
		}
		set
		{
			filterDisplayValue3 = value;
		}
	}

	/// <summary>Gets or sets the FilterValue1 property value.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string FilterValue1
	{
		get
		{
			return filterValue1;
		}
		set
		{
			filterValue1 = value;
		}
	}

	/// <summary>Gets or sets the FilterValue2 property value.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string FilterValue2
	{
		get
		{
			return filterValue2;
		}
		set
		{
			filterValue2 = value;
		}
	}

	/// <summary>Gets or sets the FilterValue3 property value.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string FilterValue3
	{
		get
		{
			return filterValue3;
		}
		set
		{
			filterValue3 = value;
		}
	}

	/// <summary>Gets or sets the FilterType1 property value.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string FilterType1
	{
		get
		{
			return filterType1;
		}
		set
		{
			filterType1 = value;
		}
	}

	/// <summary>Gets or sets the FilterType2 property value.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string FilterType2
	{
		get
		{
			return filterType2;
		}
		set
		{
			filterType2 = value;
		}
	}

	/// <summary>Gets or sets the FilterType3 property value.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string FilterType3
	{
		get
		{
			return filterType3;
		}
		set
		{
			filterType3 = value;
		}
	}

	[Category("CategoryConfigureQuery")]
	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool FilterIncludeChildren1
	{
		get
		{
			return filterIncludeChildren1;
		}
		set
		{
			filterIncludeChildren1 = value;
		}
	}

	[Category("CategoryConfigureQuery")]
	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool FilterIncludeChildren2
	{
		get
		{
			return filterIncludeChildren2;
		}
		set
		{
			filterIncludeChildren2 = value;
		}
	}

	[Category("CategoryConfigureQuery")]
	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool FilterIncludeChildren3
	{
		get
		{
			return filterIncludeChildren3;
		}
		set
		{
			filterIncludeChildren3 = value;
		}
	}

	[Category("CategoryConfigureQuery")]
	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool Filter1IsCustomValue
	{
		get
		{
			return filter1IsCustomValue;
		}
		set
		{
			filter1IsCustomValue = value;
		}
	}

	[Category("CategoryConfigureQuery")]
	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool Filter2IsCustomValue
	{
		get
		{
			return filter2IsCustomValue;
		}
		set
		{
			filter2IsCustomValue = value;
		}
	}

	[Category("CategoryConfigureQuery")]
	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool Filter3IsCustomValue
	{
		get
		{
			return filter3IsCustomValue;
		}
		set
		{
			filter3IsCustomValue = value;
		}
	}

	/// <summary>Gets or sets the CommonViewFields property for this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ContentByQueryWebPart" /> object.</summary>
	/// <returns>Additional fields for use by the ContentQueryWebPart object.</returns>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string CommonViewFields
	{
		get
		{
			return commonViewFields;
		}
		set
		{
			commonViewFields = value;
		}
	}

	/// <summary>Gets or sets the SystemViewFields for the query.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string SystemViewFields
	{
		get
		{
			return systemViewFields;
		}
		set
		{
			systemViewFields = value;
		}
	}

	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string DataMappingViewFields
	{
		get
		{
			return dataMappingViewFields;
		}
		set
		{
			dataMappingViewFields = value;
		}
	}

	/// <summary>Enable the feed for this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ContentByQueryWebPart" /> object.</summary>
	[Category("CategoryConfigureLayout")]
	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool FeedEnabled
	{
		get
		{
			return feedEnabled;
		}
		set
		{
			feedEnabled = value;
		}
	}

	/// <summary>The title of this data feed.</summary>
	/// <returns>A string representing the title of this data feed.</returns>
	[Category("CategoryConfigureLayout")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string FeedTitle
	{
		get
		{
			return feedTitle;
		}
		set
		{
			feedTitle = value;
		}
	}

	/// <summary>The description of the data feed.</summary>
	/// <returns>A string representing the description of the data feed.</returns>
	[Category("CategoryConfigureLayout")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string FeedDescription
	{
		get
		{
			return feedDescription;
		}
		set
		{
			feedDescription = value;
		}
	}

	/// <summary>Column to rename after the data has been retrieved.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string DataColumnRenames
	{
		get
		{
			return dataColumnRenames;
		}
		set
		{
			dataColumnRenames = value;
		}
	}

	/// <summary>Gets or sets the list field name used to group the set of list items.</summary>
	[Category("CategoryConfigureLayout")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string GroupBy
	{
		get
		{
			return groupBy;
		}
		set
		{
			groupBy = value;
		}
	}

	/// <summary>Gets or sets the list field type used to group the set of list items.</summary>
	[Category("CategoryConfigureLayout")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string GroupByFieldType
	{
		get
		{
			return groupByFieldType;
		}
		set
		{
			if (value != null)
			{
				groupByFieldType = value;
			}
		}
	}

	/// <summary>Gets or sets the direction of the group order for the list items.</summary>
	[Category("CategoryConfigureLayout")]
	[DefaultValue(SortDirection.Asc)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public SortDirection GroupByDirection
	{
		get
		{
			return groupByDirection;
		}
		set
		{
			groupByDirection = value;
		}
	}

	/// <summary>Gets or sets the list field name used to sort the set of list items.</summary>
	/// <returns>The list field name used to sort the set of list items.</returns>
	[Category("CategoryConfigureLayout")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string SortBy
	{
		get
		{
			return sortBy;
		}
		set
		{
			sortBy = value;
		}
	}

	/// <summary>Gets or sets the list field type used to sort the set of list items.</summary>
	/// <returns>The list field type used to sort the set of list items.</returns>
	[Category("CategoryConfigureLayout")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string SortByFieldType
	{
		get
		{
			return sortByFieldType;
		}
		set
		{
			if (value != null)
			{
				sortByFieldType = value;
			}
		}
	}

	/// <summary>Gets or sets the direction of the sort order for the list items.</summary>
	/// <returns>The direction of the sort order for the list items.</returns>
	[Category("CategoryConfigureLayout")]
	[DefaultValue(SortDirection.Asc)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public SortDirection SortByDirection
	{
		get
		{
			return sortByDirection;
		}
		set
		{
			sortByDirection = value;
		}
	}

	/// <summary>Gets or sets the limit of number of items to query.</summary>
	[Category("CategoryConfigureLayout")]
	[DefaultValue(15)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public int ItemLimit
	{
		get
		{
			return itemLimit;
		}
		set
		{
			if (value < 0)
			{
				itemLimit = -1;
			}
			else
			{
				itemLimit = value;
			}
		}
	}

	[Category("CategoryConfigureLayout")]
	[DefaultValue(null)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string DataMappings
	{
		get
		{
			if (dataMappings == null)
			{
				createDefaultDataMapping();
			}
			return dataMappings;
		}
		set
		{
			dataMappings = value;
		}
	}

	/// <summary>The server template number to query for.</summary>
	/// <returns>An integer representing the server template number to query for.</returns>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("850")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string ServerTemplate
	{
		get
		{
			return serverTemplate;
		}
		set
		{
			serverTemplate = value;
		}
	}

	/// <summary>The base type number to query for.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string BaseType
	{
		get
		{
			return baseType;
		}
		set
		{
			baseType = value;
		}
	}

	/// <summary>Gets or sets whether the URL for items should use the View Property page.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool UseCopyUtil
	{
		get
		{
			return useCopyUtil;
		}
		set
		{
			useCopyUtil = value;
		}
	}

	private bool ItemsHaveStreams
	{
		get
		{
			if (!string.IsNullOrEmpty(BaseType))
			{
				return BaseType == SPBaseType.DocumentLibrary.ToString("d");
			}
			if (!(ServerTemplate == SPListTemplateType.DocumentLibrary.ToString("d")) && !(ServerTemplate == SPListTemplateType.PictureLibrary.ToString("d")))
			{
				return ServerTemplate == ((SPListTemplateType)851).ToString("d");
			}
			return true;
		}
	}

	/// <summary>Gets or sets whether this <see cref="P:Microsoft.SharePoint.Publishing.WebControls.ContentByQueryWebPart" /> should use the cache to retrieve its data.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue(true)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool UseCache
	{
		get
		{
			return useCache;
		}
		set
		{
			useCache = value;
		}
	}

	/// <summary>Determines whether to filter by audience.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool FilterByAudience
	{
		get
		{
			return filterByAudience;
		}
		set
		{
			filterByAudience = value;
		}
	}

	/// <summary>Whether to show items that have no audiences associated with them. </summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue(true)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool ShowUntargetedItems
	{
		get
		{
			return showUntargetedItems;
		}
		set
		{
			showUntargetedItems = value;
		}
	}

	[Category("CategoryConfigureQuery")]
	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool FilterByContextTerm
	{
		get
		{
			return filterByContextTerm;
		}
		set
		{
			filterByContextTerm = value;
		}
	}

	/// <summary>Delegate called to process data before it is sent to the XSL transform.</summary>
	[Browsable(false)]
	[DefaultValue(null)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[WebPartStorage(Storage.None)]
	public ProcessData ProcessDataDelegate
	{
		get
		{
			return processDataDelegate;
		}
		set
		{
			processDataDelegate = value;
		}
	}

	/// <summary>Data to use for the XSL transform.</summary>
	/// <returns>Data to use for the XSL transform.</returns>
	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[WebPartStorage(Storage.None)]
	public DataTable Data
	{
		get
		{
			return results.Data;
		}
		set
		{
			if (results == null)
			{
				results = new SiteDataResults(value, isPartial: true);
			}
			else
			{
				results.Data = value;
			}
		}
	}

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[WebPartStorage(Storage.None)]
	public SiteDataResults Results
	{
		get
		{
			return results;
		}
		set
		{
			results = value;
		}
	}

	private string ErrorText
	{
		get
		{
			return errorText;
		}
		set
		{
			errorText = value;
		}
	}

	/// <summary>Additional filter fields to show in the tool pane.</summary>
	[Category("CategoryConfigureQuery")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string AdditionalFilterFields
	{
		get
		{
			return additionalFilterFields;
		}
		set
		{
			additionalFilterFields = value;
		}
	}

	/// <summary>Additional group and sortable fields to show in the tool pane.</summary>
	[Category("CategoryConfigureLayout")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string AdditionalGroupAndSortFields
	{
		get
		{
			return additionalGroupAndSortFields;
		}
		set
		{
			additionalGroupAndSortFields = value;
		}
	}

	[Browsable(false)]
	[DefaultValue(null)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[WebPartStorage(Storage.None)]
	internal Hashtable AllFieldsForFilters
	{
		get
		{
			if (allFieldsForFilters == null)
			{
				createAllFieldsForFilters();
			}
			return allFieldsForFilters;
		}
	}

	[Browsable(false)]
	[DefaultValue(null)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[WebPartStorage(Storage.None)]
	internal Hashtable AllFieldsForDataViewMapping
	{
		get
		{
			if (allFieldsForDataViewMapping == null)
			{
				createAllFieldsForDataViewMapping();
			}
			return allFieldsForDataViewMapping;
		}
	}

	[Browsable(false)]
	[DefaultValue(null)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[WebPartStorage(Storage.None)]
	internal ArrayList ItemStyleList
	{
		get
		{
			if (itemStyleList == null)
			{
				createItemStyleList();
			}
			return itemStyleList;
		}
	}

	[Browsable(false)]
	[DefaultValue(null)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[WebPartStorage(Storage.None)]
	internal ArrayList AllSlotNames
	{
		get
		{
			if (allSlotNames == null)
			{
				createAllSlotNames();
			}
			return allSlotNames;
		}
	}

	[Browsable(false)]
	[DefaultValue(null)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[WebPartStorage(Storage.None)]
	internal Hashtable SlotNamesOfAllItemStyles
	{
		get
		{
			if (slotNamesOfAllItemStyles == null)
			{
				createSlotNamesOfAllItemStyles();
			}
			return slotNamesOfAllItemStyles;
		}
	}

	[Browsable(false)]
	[DefaultValue(null)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[WebPartStorage(Storage.None)]
	internal Hashtable HiddenSlotNames
	{
		get
		{
			if (hiddenSlotNames == null)
			{
				createHiddenSlotNames();
			}
			return hiddenSlotNames;
		}
	}

	internal static Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, string> ContentTypeNameFieldIdCache
	{
		get
		{
			if (contentTypeNameFieldIdCache == null)
			{
				contentTypeNameFieldIdCache = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, string>();
				PrePopulateContentTypeNameFieldIdCache();
			}
			return contentTypeNameFieldIdCache;
		}
	}

	private bool IsQueryOverriddenToSingleListScope
	{
		get
		{
			if (!isQueryScopeForListsOverrideChecked)
			{
				if (string.IsNullOrEmpty(ListsOverride))
				{
					isQueryOverriddenToSingleListScope = false;
				}
				else
				{
					XmlDocument xmlDocument = new XmlDocument();
					try
					{
						using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(ListsOverride)))
						{
							xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
							xmlDocument.Load(xmlTextReader);
						}
						XmlNodeList elementsByTagName = xmlDocument.GetElementsByTagName("List");
						isQueryOverriddenToSingleListScope = elementsByTagName.Count == 1;
					}
					catch (XmlException)
					{
						isQueryOverriddenToSingleListScope = false;
					}
				}
				isQueryScopeForListsOverrideChecked = true;
			}
			return isQueryOverriddenToSingleListScope;
		}
	}

	private Grouping groupingMode
	{
		get
		{
			Grouping result = Grouping.Field;
			if (string.IsNullOrEmpty(GroupBy))
			{
				result = Grouping.None;
			}
			else if (string.Compare(GroupBy, "ProjectProperty.Title", StringComparison.OrdinalIgnoreCase) == 0)
			{
				result = Grouping.Site;
			}
			else if (GroupBy.Equals(CrossListQueryCacheConstants.AudienceFieldColumnId, StringComparison.OrdinalIgnoreCase))
			{
				result = Grouping.Audience;
			}
			return result;
		}
	}

	private bool isEditMode
	{
		get
		{
			if (IsDesignTime())
			{
				return false;
			}
			return ConsoleUtilities.GetContextualControlMode(Page) == SPControlMode.Edit;
		}
	}

	private bool HasHiddenStyle
	{
		get
		{
			if (!hasHiddenStyleInit)
			{
				createItemStyleList();
			}
			return hasHiddenStyle;
		}
	}

	private SPList TargetList
	{
		get
		{
			if (targetList == null)
			{
				string listId = getListId();
				bool shouldDisposeWeb;
				SPWeb web = getWeb(MakeServerRelUrl(webUrl), out shouldDisposeWeb);
				if (!string.IsNullOrEmpty(listId))
				{
					try
					{
						Guid uniqueID = new Guid(listId);
						targetList = web.Lists[uniqueID];
					}
					catch (FormatException)
					{
					}
					catch (ArgumentException)
					{
					}
				}
				if (targetList == null && !string.IsNullOrEmpty(ListName))
				{
					targetList = getList(SPContext.Current.Web, ListName);
				}
			}
			return targetList;
		}
	}

	private SPFieldCollection TargetFields
	{
		get
		{
			if (targetFields == null)
			{
				if (CurrentQueryScope() == QueryScope.List)
				{
					targetFields = TargetList.Fields;
				}
				else
				{
					targetFields = SPContext.Current.Web.AvailableFields;
				}
			}
			return targetFields;
		}
	}

	private ICachedListItem CachedListItemOfPage
	{
		get
		{
			if (cachedListItem == null)
			{
				if (string.IsNullOrEmpty(HttpContext.Current.Request.QueryString["pageurl"]))
				{
					ULS.SendTraceTag(1719297841u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "ContentByQueryWebPart: RSS feed request \"pageurl\" parameter is missing {0}", CommonUtilities.CurrentUri.ToString());
					throw new ContentByQueryWebPartException(string.Empty);
				}
				ICacheManager manager = CacheManagerFactory.GetManager(SPContext.Current.Site);
				cachedListItem = manager.ObjectFactory.CreateListItemFromUrl(SPHttpUtility.UrlKeyValueDecode(HttpContext.Current.Request.QueryString["pageurl"]), SPContext.Current.Web, enableCheckedOutItem: true);
				if (cachedListItem == null)
				{
					cachedListItem = manager.ObjectFactory.CreatePageFromUrl(SPHttpUtility.UrlKeyValueEncode(HttpContext.Current.Request.QueryString["pageurl"]), SPContext.Current.Web);
				}
			}
			return cachedListItem;
		}
	}

	private SPListItem ListItemOfPage
	{
		get
		{
			if (pageListItem == null)
			{
				if (string.IsNullOrEmpty(HttpContext.Current.Request.QueryString["pageurl"]))
				{
					ULS.SendTraceTag(1719297842u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "ContentByQueryWebPart: RSS feed request \"pageurl\" parameter is missing {0}", CommonUtilities.CurrentUri.ToString());
					throw new ContentByQueryWebPartException(string.Empty);
				}
				pageListItem = SPContext.Current.Web.GetListItem(SPHttpUtility.UrlKeyValueDecode(HttpContext.Current.Request.QueryString["pageurl"]));
			}
			return pageListItem;
		}
	}

	/// <summary>Creates a Content Query Web Part object.</summary>
	public ContentByQueryWebPart()
		: base("/Style Library/XSL Style Sheets/ContentQueryMain.xsl", "/Style Library/XSL Style Sheets/Header.xsl", "/Style Library/XSL Style Sheets/ItemStyle.xsl")
	{
	}

	/// <summary>Creates a Content Query Web Part object with default XSL.</summary>
	/// <param name="defaultMainXsl">Main XSL to use if MainXslLink is not specified.</param>
	/// <param name="defaultHeaderXsl">Header XSL to use if HeaderXslLink is not specified.</param>
	/// <param name="defaultItemXsl">Item XSL to use if ItemXslLink is not specified.</param>
	public ContentByQueryWebPart(string defaultMainXsl, string defaultHeaderXsl, string defaultItemXsl)
		: base(defaultMainXsl, defaultHeaderXsl, defaultItemXsl)
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (PlayMediaInBrowser)
		{
			ScriptLink.RegisterOnDemand(Page, "mediaplayer.js", localizable: false);
			ScriptLink.RegisterOnDemand(Page, "SP.Publishing.Resources.resx", localizable: false);
			string scriptLiteralToEncode = ((!string.IsNullOrEmpty(MediaPlayerStyleSource)) ? MediaPlayerStyleSource : MediaPlayerExtensions.GetDefaultMediaPlayerTemplateSource(SPContext.Current.Web));
			SPPageContentManager.RegisterStartupScript(Page, typeof(MediaWebPart), ClientID + "_initMediaLinks", "function " + ClientID + "_init() {\r\n    EnsureScript('mediaplayer.js', \r\n        typeof(mediaPlayer) != 'undefined' ? typeof(mediaPlayer.attachToMediaLinks) : 'undefined');\r\n    ExecuteOrDelayUntilScriptLoaded(\r\n        function() {\r\n            if (Silverlight.isInstalled('2.0')) {\r\n                mediaPlayer.createOverlayPlayer();\r\n                mediaPlayer.attachToMediaLinks(document.getElementById('cbqwp" + ClientID + "'), " + Microsoft.SharePoint.JsonUtilities.Serializer.Shared.SerializeToJson(MediaWebPart.MediaFileExtensions) + ",'" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "');\r\n            }\r\n        }, 'mediaplayer.js');\r\n}\r\nif (_spBodyOnLoadFunctionNames != null) { _spBodyOnLoadFunctionNames.push('" + ClientID + "_init'); }\r\n");
		}
	}

	private static void verifyNotNull(object o, string methodName, string objectName)
	{
		if (o == null)
		{
			ULS.SendTraceTag(1714763631u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ContentByQueryWebPart::{0}() : {1} is null", methodName, objectName);
		}
	}

	/// <summary>Use this method to change the XSL argument list generated by the base class before it is passed to the XSL transform.</summary>
	/// <param name="argList">Argument list generated by the base class.</param>
	protected override void ModifyXsltArgumentList(ArgumentClassWrapper argList)
	{
		ULS.SendTraceTag(6624010u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "ContentByQueryWebPart.ModifyXsltArgumentList: Executing ModifyXsltArgumentList.");
		verifyNotNull(SPContext.Current, "ModifyXsltArgumentList", "SPContext.Current");
		verifyNotNull(SPContext.Current.Site, "ModifyXsltArgumentList", "SPContext.Current.Site");
		verifyNotNull(argList, "ModifyXsltArgumentList", "argList");
		ICacheManager manager = CacheManagerFactory.GetManager(SPContext.Current.Site);
		verifyNotNull(manager, "ModifyXsltArgumentList", "cm");
		ICachedPage pageForCurrentItem = manager.ObjectFactory.GetPageForCurrentItem();
		argList.AddParameter("cbq_columnwidth", string.Empty, 100 / DisplayColumns);
		argList.AddParameter("cbq_iseditmode", string.Empty, isEditMode);
		if (!string.IsNullOrEmpty(ErrorText))
		{
			argList.AddParameter("cbq_errortext", string.Empty, ErrorText);
		}
		else if (!IsConfigured())
		{
			if (base.Zone != null)
			{
				string value = string.Format(CultureInfo.CurrentCulture, Resources.GetString("CbqWebPartNotConfigured"), new object[2]
				{
					"<a href=\"" + ToolPane.GetShowToolPaneEvent(this, WebPartManager.EditDisplayMode) + "\">",
					"</a>"
				});
				argList.AddParameter("cbq_viewemptytext", string.Empty, value);
			}
			else
			{
				argList.AddParameter("cbq_viewemptytext", string.Empty, Resources.GetString("CbqWebPartNotConfiguredNoLink"));
			}
		}
		else if (base.Zone != null)
		{
			string value2 = string.Format(CultureInfo.CurrentCulture, Resources.GetString("CbqWebPartViewEmptyText"), new object[2]
			{
				"<a href=\"" + ToolPane.GetShowToolPaneEvent(this, WebPartManager.EditDisplayMode) + "\">",
				"</a>"
			});
			argList.AddParameter("cbq_viewemptytext", string.Empty, value2);
		}
		else
		{
			argList.AddParameter("cbq_viewemptytext", string.Empty, Resources.GetString("CbqWebPartViewEmptyTextNoLink"));
		}
		argList.AddParameter("UseCopyUtil", string.Empty, UseCopyUtil);
		argList.AddParameter("ItemsHaveStreams", string.Empty, ItemsHaveStreams);
		string text = SPContext.Current.Site.ServerRelativeUrl;
		verifyNotNull(text, "ModifyXsltArgumentList", "rootSiteRel");
		verifyNotNull(SPContext.Current.Web, "ModifyXsltArgumentList", "SPContext.Current.Web");
		verifyNotNull(CommonUtilities.CurrentUri, "ModifyXsltArgumentList", "CommonUtilities.RealCurrentUri");
		if (text.Equals("/"))
		{
			text = string.Empty;
		}
		argList.AddParameter("RootSiteRef", string.Empty, text);
		argList.AddParameter("SiteId", string.Empty, SPContext.Current.Site.ID.ToString());
		argList.AddParameter("WebUrl", string.Empty, SPHttpUtility.UrlKeyValueEncode(SPContext.Current.Web.ServerRelativeUrl));
		argList.AddParameter("Source", string.Empty, SPHttpUtility.UrlKeyValueEncode(SPHttpUtility.UrlPathEncode(CommonUtilities.CurrentUri.ToString(), allowHashParameter: true, encodeUnicodeCharacters: true)));
		if (pageForCurrentItem != null)
		{
			argList.AddParameter("PageId", string.Empty, pageForCurrentItem.UniqueId.ToString());
			argList.AddParameter("CBQPageUrl", string.Empty, SPHttpUtility.UrlKeyValueEncode(pageForCurrentItem.Url));
		}
		else if (SPContext.Current.File != null)
		{
			argList.AddParameter("PageId", string.Empty, SPContext.Current.File.UniqueId.ToString());
			argList.AddParameter("CBQPageUrl", string.Empty, SPHttpUtility.UrlKeyValueEncode(SPContext.Current.File.Url));
		}
		argList.AddParameter("WebPartId", string.Empty, base.StorageKey.ToString());
		argList.AddParameter("CBQPageUrlQueryStringForFilters", string.Empty, GetQueryStringFilters());
		string text2 = ConfigurationManager.AppSettings["FeedPageUrl"];
		if (!string.IsNullOrEmpty(text2))
		{
			argList.AddParameter("FeedPageUrl", string.Empty, SPHttpUtility.UrlPathEncode(text2, allowHashParameter: true, encodeUnicodeCharacters: true));
		}
		object obj = false;
		if (IsDesignTime())
		{
			obj = true;
			argList.AddParameter("PageUrl", string.Empty, string.Empty);
			argList.AddParameter("Group", string.Empty, "Group");
			argList.AddParameter("GroupType", string.Empty, string.Empty);
			argList.AddParameter("cbq_isgrouping", string.Empty, true);
		}
		else
		{
			switch (groupingMode)
			{
			case Grouping.Site:
			case Grouping.Field:
			case Grouping.Audience:
				argList.AddParameter("Group", string.Empty, ConvertColumnGuidToXmlLookupName(GroupBy));
				argList.AddParameter("GroupType", string.Empty, GroupByFieldType);
				argList.AddParameter("cbq_isgrouping", string.Empty, true);
				break;
			case Grouping.None:
				argList.AddParameter("cbq_isgrouping", string.Empty, false);
				break;
			}
			verifyNotNull(HttpContext.Current, "ModifyXsltArgumentList", "HttpContext.Current");
			verifyNotNull(HttpContext.Current.Cache, "ModifyXsltArgumentList", "HttpContext.Current.Cache");
			verifyNotNull(HttpContext.Current.Request, "ModifyXsltArgumentList", "HttpContext.Current.Request");
			verifyNotNull(CommonUtilities.CurrentUri, "ModifyXsltArgumentList", "CommonUtilities.RealCurrentUri");
			obj = HttpContext.Current.Cache.Get("SyndicationEnabled");
			if (obj == null)
			{
				ULS.SendTraceTag(6624011u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ContentByQueryWebPart.ModifyXsltArgumentList: Syndication value is not cached, acquiring SPWebApplication to read SyndicationEnabled property.");
				SPWebApplication sPWebApplication = SPWebApplication.Lookup(CommonUtilities.CurrentUri);
				verifyNotNull(sPWebApplication, "ModifyXsltArgumentList", "webApp");
				HttpContext.Current.Cache.Insert("SyndicationEnabled", sPWebApplication.SyndicationEnabled, null, DateTime.Now.AddSeconds(30.0), TimeSpan.Zero);
				obj = sPWebApplication.SyndicationEnabled;
			}
			argList.AddParameter("PageUrl", string.Empty, CommonUtilities.CurrentUri.ToString());
		}
		bool flag = (bool)obj && FeedEnabled;
		argList.AddParameter("FeedEnabled", string.Empty, flag);
		argList.AddParameter("FeedTitle", string.Empty, FeedTitleToDisplay());
		argList.AddParameter("FeedDescription", string.Empty, FeedDescription);
		argList.AddParameter("SiteUrl", string.Empty, SPContext.Current.Site.Url);
		argList.AddParameter("BlankTitle", string.Empty, Resources.GetString("CbqBlankTitle"));
		argList.AddParameter("BlankGroup", string.Empty, Resources.GetString("CbqBlankGroup"));
		argList.AddParameter("DataColumnTypes", string.Empty, BuildDataColumnTypeString());
		if (ClientID != null)
		{
			argList.AddParameter("ClientId", string.Empty, ClientID);
		}
		WebPartRuntime webPartRuntime = new WebPartRuntime();
		verifyNotNull(webPartRuntime, "ModifyXsltArgumentList", "runtime");
		webPartRuntime.FeedTitle = FeedTitleToDisplay();
		webPartRuntime.RenderPage = Page;
		argList.AddExtensionObject("http://schemas.microsoft.com/WebPart/v3/Publishing/runtime", webPartRuntime);
		base.ModifyXsltArgumentList(argList);
		ULS.SendTraceTag(6624012u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "ContentByQueryWebPart.ModifyXsltArgumentList: Finished executing ModifyXsltArgumentList (also from base classes).");
	}

	/// <summary>Return the tool panes that configure this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ContentByQueryWebPart" /> object..</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override ToolPart[] GetToolParts()
	{
		return new ToolPart[2]
		{
			new ContentByQueryToolPart(),
			new WebPartToolPart()
		};
	}

	protected override void EnsureList()
	{
	}

	/// <summary>Override the base class because a customized data source control was created during the Microsoft Office SharePoint Designer 2007 Data Form Web Part lifecycle.</summary>
	protected override bool ConnectToDataSourceControl()
	{
		return false;
	}

	/// <summary>Part of the view state control lifecycle.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override object SaveViewState()
	{
		if (isEditMode)
		{
			return base.SaveViewState();
		}
		return null;
	}

	/// <summary>Creates an XPathNavigator object containing the data that is rendered by the XSL transform.</summary>
	/// <param name="viewPath"></param>
	protected override XPathNavigator GetXPathNavigator(string viewPath)
	{
		if (base.DesignMode)
		{
			return base.GetXPathNavigator(viewPath);
		}
		using (new SPMonitoredScope("CBQ Query and Process Data", 100u, new SPRequestUsageCounter(), new SPExecutionTimeCounter()))
		{
			IssueQuery();
			AddContentQueryData();
			navigator = new StringDataTableXPathNavigator(Data);
			return navigator;
		}
	}

	internal StringDataTableXPathNavigator GetUsedNavigator()
	{
		return navigator;
	}

	private void fixQueryOverrideV1Format()
	{
		if (!queryOverrideFormatV1Regex.Match(QueryOverride).Success)
		{
			return;
		}
		string text = QueryOverride;
		object obj = PartCacheRead(Storage.Shared, "OverrideV1CacheData");
		if (obj != null)
		{
			OverrideV1CacheData overrideV1CacheData = (OverrideV1CacheData)obj;
			if (overrideV1CacheData.queryV1 == text)
			{
				queryOverride = overrideV1CacheData.query;
				viewFieldsOverride = overrideV1CacheData.viewFields;
				websOverride = overrideV1CacheData.webs;
				listsOverride = overrideV1CacheData.lists;
				itemLimit = overrideV1CacheData.itemLimit;
				return;
			}
		}
		XmlDocument xmlDocument = new XmlDocument();
		xmlDocument.LoadXml("<V1>" + text + "</V1>");
		XmlNode xmlNode = xmlDocument.DocumentElement.SelectSingleNode("View");
		if (xmlNode == null)
		{
			xmlNode = xmlDocument.FirstChild;
		}
		XmlNode xmlNode2 = xmlNode.SelectSingleNode("Query");
		if (xmlNode2 != null)
		{
			queryOverride = xmlNode2.InnerXml;
		}
		xmlNode2 = xmlNode.SelectSingleNode("ViewFields");
		if (xmlNode2 != null)
		{
			viewFieldsOverride = xmlNode2.InnerXml;
		}
		xmlNode2 = xmlNode.SelectSingleNode("Webs");
		if (xmlNode2 != null)
		{
			websOverride = xmlNode2.OuterXml;
		}
		xmlNode2 = xmlNode.SelectSingleNode("Lists");
		if (xmlNode2 != null)
		{
			listsOverride = xmlNode2.OuterXml;
		}
		xmlNode2 = xmlNode.SelectSingleNode("RowLimit");
		if (xmlNode2 != null)
		{
			itemLimit = Convert.ToInt32(xmlNode2.InnerXml, CultureInfo.InvariantCulture);
		}
		try
		{
			base.SaveProperties = true;
		}
		catch (WebPartPageUserException)
		{
			PartCacheWrite(Storage.Shared, "OverrideV1CacheData", new OverrideV1CacheData
			{
				queryV1 = text,
				query = QueryOverride,
				lists = ListsOverride,
				viewFields = ViewFieldsOverride,
				webs = WebsOverride,
				itemLimit = ItemLimit
			}, TimeSpan.MaxValue);
		}
	}

	private string BuildDataColumnTypeString()
	{
		StringBuilder stringBuilder = new StringBuilder();
		verifyNotNull(stringBuilder, "ModifyXsltArgumentList", "dataColumnTypes");
		verifyNotNull(addedViewFields, "ModifyXsltArgumentList", "this.addedViewFields");
		verifyNotNull(dataMappingFieldsForXSLT, "ModifyXsltArgumentList", "this.dataMappingFieldsForXSLT");
		stringBuilder.Append(";");
		IDictionaryEnumerator enumerator = addedViewFields.GetEnumerator();
		while (enumerator.MoveNext())
		{
			if (enumerator.Value != null)
			{
				stringBuilder.Append(enumerator.Key);
				stringBuilder.Append(",");
				stringBuilder.Append(enumerator.Value);
				stringBuilder.Append(";");
			}
			else
			{
				stringBuilder.Append(enumerator.Key);
				stringBuilder.Append(";");
			}
		}
		IDictionaryEnumerator enumerator2 = dataMappingFieldsForXSLT.GetEnumerator();
		while (enumerator2.MoveNext())
		{
			string text = enumerator2.Key as string;
			Hashtable hashtable = enumerator2.Value as Hashtable;
			if (hashtable == null)
			{
				ULS.SendTraceTag(1714763632u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ContentByQueryWebPart::ModifyXsltArgumentList() : typeList is null, slotName is \"{0}\"", text);
			}
			IDictionaryEnumerator enumerator3 = hashtable.GetEnumerator();
			while (enumerator3.MoveNext())
			{
				string value = enumerator3.Key as string;
				if (!string.IsNullOrEmpty(value))
				{
					stringBuilder.Append(text);
					stringBuilder.Append(",");
					stringBuilder.Append(value);
					stringBuilder.Append(";");
				}
				else
				{
					stringBuilder.Append(text);
					stringBuilder.Append(";");
				}
			}
		}
		return stringBuilder.ToString();
	}

	private CrossListQueryInfo buildCrossListQueryInfo()
	{
		CrossListQueryInfo crossListQueryInfo = new CrossListQueryInfo();
		crossListQueryInfo.FilterByAudience = FilterByAudience;
		crossListQueryInfo.GroupByAudience = GroupBy == CrossListQueryCacheConstants.AudienceFieldColumnId;
		crossListQueryInfo.GroupByAscending = GroupByDirection == SortDirection.Asc;
		crossListQueryInfo.ShowUntargetedItems = ShowUntargetedItems;
		crossListQueryInfo.UseCache = UseCache;
		crossListQueryInfo.RequestThrottleOverride = UseCache;
		if (ItemLimit >= 0)
		{
			crossListQueryInfo.RowLimit = checked((uint)((!FilterByAudience) ? ItemLimit : (ItemLimit * 5)));
		}
		else
		{
			crossListQueryInfo.RowLimit = uint.MaxValue;
		}
		if (string.IsNullOrEmpty(WebsOverride))
		{
			crossListQueryInfo.Webs = buildWebsElement();
		}
		else
		{
			crossListQueryInfo.Webs = WebsOverride;
		}
		if (string.IsNullOrEmpty(ListsOverride))
		{
			crossListQueryInfo.Lists = buildListsElement();
		}
		else
		{
			string lists = string.Format(CultureInfo.InvariantCulture, ListsOverride, new object[1] { getListId() });
			crossListQueryInfo.Lists = lists;
		}
		if (string.IsNullOrEmpty(QueryOverride))
		{
			crossListQueryInfo.Query = buildQueryElements();
		}
		else
		{
			crossListQueryInfo.Query = QueryOverride;
		}
		if (string.IsNullOrEmpty(ViewFieldsOverride))
		{
			crossListQueryInfo.ViewFields = buildViewFieldsElements();
			if (crossListQueryInfo.FilterByAudience || crossListQueryInfo.GroupByAudience)
			{
				crossListQueryInfo.AudienceFieldId = getCorrectFormatForFieldRef(CrossListQueryCacheConstants.AudienceFieldColumnId);
			}
		}
		else
		{
			crossListQueryInfo.ViewFields = ViewFieldsOverride;
			if (addedViewFields.Count == 0)
			{
				AddViewFieldsFromOverride();
			}
		}
		crossListQueryInfo.WebUrl = MakeServerRelUrl(WebUrl).TrimEnd('/');
		return crossListQueryInfo;
	}

	private string FeedTitleToDisplay()
	{
		if (!string.IsNullOrEmpty(FeedTitle))
		{
			return FeedTitle;
		}
		return Title;
	}

	/// <summary>Returns a <see cref="T:Microsoft.SharePoint.Publishing.CbqQueryVersionInfo" /> object that is based on this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ContentByQueryWebPart" /> object.</summary>
	public CbqQueryVersionInfo BuildCbqQueryVersionInfo()
	{
		CbqQueryVersionInfo cbqQueryVersionInfo = new CbqQueryVersionInfo();
		cbqQueryVersionInfo.VersionCrossListQueryInfo = buildCrossListQueryInfo();
		cbqQueryVersionInfo.WebAndBelow = CurrentQueryScope() == QueryScope.WebAndBelow;
		cbqQueryVersionInfo.FeedTitle = FeedTitleToDisplay();
		cbqQueryVersionInfo.FeedDescription = FeedDescription;
		cbqQueryVersionInfo.ProcessDataDelegate = ProcessDataDelegate;
		cbqQueryVersionInfo.UseCopyUtil = UseCopyUtil;
		cbqQueryVersionInfo.DataColumnRenames = DataColumnRenames;
		cbqQueryVersionInfo.DataMappings = DataMappings;
		return cbqQueryVersionInfo;
	}

	private bool IsConfigured()
	{
		return !string.IsNullOrEmpty(ServerTemplate);
	}

	private void IssueQuery()
	{
		ULS.SendTraceTag(7995852u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ContentByQueryWebPart: Issuing query");
		if (results != null)
		{
			return;
		}
		if (!IsConfigured())
		{
			DataTable dataTable = new DataTable();
			dataTable.Locale = CultureInfo.InvariantCulture;
			results = new SiteDataResults(dataTable, isPartial: false);
			return;
		}
		try
		{
			CrossListQueryInfo queryCacheInfo = buildCrossListQueryInfo();
			string logInfo = Resources.GetString("CbqLogWebPartTitle") + Title;
			CrossListQueryCache crossListQueryCache = new CrossListQueryCache(queryCacheInfo, logInfo);
			results = crossListQueryCache.GetSiteDataResults(SPContext.Current.Site, useSpQueryOnList: true);
			if (ProcessDataDelegate != null)
			{
				Data = ProcessDataDelegate(Data);
			}
			if (results.Partial && isEditMode && SPContext.Current.Web.DoesUserHavePermissions(SPBasePermissions.AddAndCustomizePages))
			{
				Controls.Add(IndexedListQueryExecutionContext.CreateSimplePartialResutlsWarningControl());
			}
		}
		catch (SPQueryThrottledException)
		{
			ErrorText = Resources.GetString("CbqErrorThrottled");
		}
		catch (WebPartPageUserException)
		{
			ErrorText = Resources.GetString("CbqErrorMalformedQuery");
		}
		catch (SPException)
		{
			ErrorText = Resources.GetString("CbqErrorMalformedQuery");
		}
		catch (ArgumentException)
		{
			ErrorText = Resources.GetString("CbqErrorMalformedQuery");
		}
		catch (InvalidOperationException)
		{
			ErrorText = Resources.GetString("CbqErrorMalformedQuery");
		}
		catch (FileNotFoundException)
		{
			ErrorText = Resources.GetString("CbqErrorMalformedQuery");
		}
		catch (SqlException)
		{
			ErrorText = Resources.GetString("CbqErrorBackend");
		}
		catch (UnauthorizedAccessException)
		{
			ErrorText = Resources.GetString("CbqErrorBackend");
		}
		finally
		{
			if (results == null)
			{
				DataTable dataTable2 = new DataTable();
				dataTable2.Locale = CultureInfo.InvariantCulture;
				results = new SiteDataResults(dataTable2, isPartial: true);
			}
		}
	}

	/// <summary>Returns the current query scope of this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ContentByQueryWebPart object." /></summary>
	public QueryScope CurrentQueryScope()
	{
		QueryScope result = QueryScope.SiteCollection;
		if (!string.IsNullOrEmpty(WebUrl) && (!string.IsNullOrEmpty(ListGuid) || !string.IsNullOrEmpty(ListName) || IsQueryOverriddenToSingleListScope))
		{
			result = QueryScope.List;
		}
		else if (!string.IsNullOrEmpty(WebUrl) && string.IsNullOrEmpty(ListGuid) && string.IsNullOrEmpty(ListName) && !IsQueryOverriddenToSingleListScope)
		{
			result = QueryScope.WebAndBelow;
		}
		return result;
	}

	private string buildViewFieldsElements()
	{
		StringBuilder stringBuilder = new StringBuilder();
		addedViewFields.Clear();
		addDefaultViewFieldsChildElements(stringBuilder);
		addViewFieldsChildElements(stringBuilder, SystemViewFields);
		addViewFieldsChildElements(stringBuilder, CommonViewFields);
		addViewFieldsChildElements(stringBuilder, DataMappingViewFields);
		addSpecifiedViewFieldsChildElements(stringBuilder);
		return stringBuilder.ToString();
	}

	private void addDefaultViewFieldsChildElements(StringBuilder sb)
	{
		if (CurrentQueryScope() == QueryScope.List)
		{
			addViewField(sb, ContentByQueryWebPartConstants.titleColumnName, "Text");
			addViewField(sb, ContentByQueryWebPartConstants.fileRefColumnName, "Lookup");
			addViewField(sb, ContentByQueryWebPartConstants.idColumnName, "Counter");
			addViewField(sb, ContentByQueryWebPartConstants.modifiedColumnName, "DateTime");
			addViewField(sb, ContentByQueryWebPartConstants.authorColumnName, "User");
			addViewField(sb, ContentByQueryWebPartConstants.editorColumnName, "User");
			addViewField(sb, ContentByQueryWebPartConstants.createdColumnName, "DateTime");
			addViewField(sb, ContentByQueryWebPartConstants.fsobjTypeColumnName, "Lookup");
			addViewField(sb, ContentByQueryWebPartConstants.permMaskColumnName, "Text");
			addViewField(sb, ContentByQueryWebPartConstants.progIdColumnName, "Lookup");
			addViewField(sb, ContentByQueryWebPartConstants.fileSizeColumnName, "Lookup");
			addViewField(sb, ContentByQueryWebPartConstants.fileTypeColumnName, "Text");
			addViewField(sb, ContentByQueryWebPartConstants.rollupImageColumnName, "Image");
			addViewField(sb, ContentByQueryWebPartConstants.levelColumnName, "Number");
			addViewField(sb, ContentByQueryWebPartConstants.descriptionColumnName, "Note");
		}
		else
		{
			addViewField(sb, ContentByQueryWebPartConstants.titleColumnId, "Text");
			addViewField(sb, ContentByQueryWebPartConstants.fileRefColumnId, "Lookup");
			addViewField(sb, ContentByQueryWebPartConstants.idColumnId, "Counter");
			addViewField(sb, ContentByQueryWebPartConstants.modifiedColumnId, "DateTime");
			addViewField(sb, ContentByQueryWebPartConstants.authorColumnId, "User");
			addViewField(sb, ContentByQueryWebPartConstants.editorColumnId, "User");
			addViewField(sb, ContentByQueryWebPartConstants.createdColumnId, "DateTime");
			addViewField(sb, ContentByQueryWebPartConstants.fsobjTypeColumnId, "Lookup");
			addViewField(sb, ContentByQueryWebPartConstants.permMaskColumnId, "Text");
			addViewField(sb, ContentByQueryWebPartConstants.progIdColumnId, "Lookup");
			addViewField(sb, ContentByQueryWebPartConstants.fileSizeColumnId, "Lookup");
			addViewField(sb, ContentByQueryWebPartConstants.fileTypeColumnId, "Text");
			addViewField(sb, ContentByQueryWebPartConstants.rollupImageColumnId, "Image");
			addViewField(sb, ContentByQueryWebPartConstants.levelColumnId, "Number");
			addViewField(sb, ContentByQueryWebPartConstants.descriptionColumnId, "Note");
		}
	}

	private void addViewFieldsChildElements(StringBuilder sb, string viewFields)
	{
		if (string.IsNullOrEmpty(viewFields))
		{
			return;
		}
		string[] array = viewFields.Split(';');
		for (int i = 0; i < array.Length; i = checked(i + 1))
		{
			string text = array[i];
			if (string.IsNullOrEmpty(array[i]))
			{
				continue;
			}
			string[] array2 = text.Split(',');
			string text2 = array2[0];
			if (!string.IsNullOrEmpty(text2))
			{
				if (array2.Length > 1)
				{
					addViewField(sb, text2, array2[1]);
				}
				else
				{
					addViewField(sb, text2);
				}
			}
		}
	}

	private void addSpecifiedViewFieldsChildElements(StringBuilder sb)
	{
		if (!string.IsNullOrEmpty(FilterField1))
		{
			addViewField(sb, FilterField1, FilterType1);
			if (!string.IsNullOrEmpty(FilterField2))
			{
				addViewField(sb, FilterField2, FilterType2);
				if (!string.IsNullOrEmpty(FilterField3))
				{
					addViewField(sb, FilterField3, FilterType3);
				}
			}
		}
		switch (groupingMode)
		{
		case Grouping.Site:
			addProjectPropertyViewField(sb, "Title");
			break;
		case Grouping.Field:
		case Grouping.Audience:
			if (!string.IsNullOrEmpty(GroupBy))
			{
				addViewField(sb, GroupBy, GroupByFieldType);
			}
			break;
		}
		if (!string.IsNullOrEmpty(SortBy))
		{
			addViewField(sb, SortBy, SortByFieldType);
		}
		if (FilterByAudience)
		{
			addViewField(sb, CrossListQueryCacheConstants.AudienceFieldColumnId, "TargetTo");
		}
	}

	private void addViewField(StringBuilder sb, string viewFieldRef, string viewFieldType)
	{
		viewFieldRef = getCorrectFormatForFieldRef(viewFieldRef);
		if (!string.IsNullOrEmpty(viewFieldRef) && !addedViewFields.ContainsKey(viewFieldRef))
		{
			sb.Append(buildFieldRefElement(viewFieldRef, viewFieldType));
			addedViewFields.Add(viewFieldRef, viewFieldType);
		}
	}

	private void addViewField(StringBuilder sb, string viewFieldRef)
	{
		viewFieldRef = getCorrectFormatForFieldRef(viewFieldRef);
		if (!string.IsNullOrEmpty(viewFieldRef) && !addedViewFields.ContainsKey(viewFieldRef))
		{
			sb.Append(buildFieldRefElement(viewFieldRef));
			addedViewFields.Add(viewFieldRef, null);
		}
	}

	private string getCorrectFormatForFieldRef(string fieldRef)
	{
		bool flag = false;
		Guid parsedGuid = Guid.Empty;
		flag = StringUtility.TryParseGuid(fieldRef, out parsedGuid);
		SPField sPField = null;
		if (CurrentQueryScope() == QueryScope.List)
		{
			if (flag)
			{
				string fieldName = null;
				if (correctedFieldReferences.ContainsKey(fieldRef))
				{
					fieldName = correctedFieldReferences[fieldRef];
				}
				else if (fieldRef.Equals(CrossListQueryCacheConstants.AudienceFieldColumnId, StringComparison.OrdinalIgnoreCase) || !TryGetFieldNameFromCache(parsedGuid, out fieldName))
				{
					ULS.SendTraceTag(930036019u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "ContentByQueryWebPart: Performance degradation due to guid field ref {0} for a single-list CBQ.", fieldRef);
					sPField = getFieldFromCollection(parsedGuid, null, TargetList.Fields);
				}
				if (sPField != null)
				{
					fieldName = sPField.InternalName;
					AddFieldNameToCache(parsedGuid, fieldName);
					correctedFieldReferences.Add(fieldRef, fieldName);
				}
				return fieldName;
			}
			return fieldRef;
		}
		if (!flag)
		{
			string value = null;
			if (correctedFieldReferences.ContainsKey(fieldRef))
			{
				value = correctedFieldReferences[fieldRef];
			}
			else if (!correctedGlobalFieldReferences.TryGetValue(webId.ToString() + fieldRef, out value))
			{
				ULS.SendTraceTag(1702114167u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "ContentByQueryWebPart: Performance degradation due to non-guid field ref {0} for a multi-list CBQ.", fieldRef);
				sPField = getFieldFromCollection(Guid.Empty, fieldRef, SPContext.Current.Web.AvailableFields);
				if (sPField != null)
				{
					value = sPField.Id.ToString("B");
					correctedFieldReferences.Add(fieldRef, value);
				}
				correctedGlobalFieldReferences.TryAdd(webId.ToString() + fieldRef, value);
			}
			return value;
		}
		return fieldRef;
	}

	private void addProjectPropertyViewField(StringBuilder sb, string viewFieldName)
	{
		if (!addedViewFields.ContainsKey("ProjectProperty." + viewFieldName))
		{
			sb.Append(buildProjectPropertyElement(viewFieldName));
			addedViewFields.Add("ProjectProperty." + viewFieldName, null);
		}
	}

	private string buildListsElement()
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (!string.IsNullOrEmpty(BaseType))
		{
			stringBuilder.Append("<Lists BaseType=\"" + HttpEncodingUtility.HtmlAttributeEncode(BaseType) + "\">");
		}
		else
		{
			stringBuilder.Append("<Lists ServerTemplate=\"" + HttpEncodingUtility.HtmlAttributeEncode(ServerTemplate) + "\">");
		}
		if (CurrentQueryScope() == QueryScope.List)
		{
			stringBuilder.Append("<List ID=\"");
			stringBuilder.Append(getListId());
			stringBuilder.Append("\"/>");
		}
		stringBuilder.Append("</Lists>");
		return stringBuilder.ToString();
	}

	internal string getListId()
	{
		if (!string.IsNullOrEmpty(ListGuid))
		{
			return ListGuid;
		}
		if (!string.IsNullOrEmpty(ListName))
		{
			object obj = PartCacheRead(Storage.Shared, "ListCacheData");
			if (obj != null)
			{
				ListCacheData listCacheData = (ListCacheData)obj;
				if (listCacheData.listName == ListName)
				{
					ListGuid = listCacheData.listGuid;
					return listCacheData.listGuid;
				}
			}
			string listGuid = "";
			try
			{
				Guid siteId = SPContext.Current.Site.ID;
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					using SPSite sPSite = new SPSite(siteId);
					using SPWeb web = sPSite.OpenWeb(MakeServerRelUrl(webUrl));
					listGuid = getListGuid(web, ListName);
				});
				base.SaveProperties = true;
			}
			catch (WebPartPageUserException)
			{
				PartCacheWrite(Storage.Shared, "ListCacheData", new ListCacheData
				{
					listName = ListName,
					listGuid = listGuid
				}, TimeSpan.MaxValue);
			}
			ListGuid = listGuid;
		}
		return ListGuid;
	}

	private string buildWebsElement()
	{
		if (CurrentQueryScope() == QueryScope.WebAndBelow || CurrentQueryScope() == QueryScope.SiteCollection)
		{
			return "<Webs Scope=\"Recursive\" />";
		}
		return string.Empty;
	}

	private string buildQueryElements()
	{
		StringBuilder stringBuilder = new StringBuilder();
		buildWhereClause(stringBuilder);
		buildOrderByClause(stringBuilder);
		return stringBuilder.ToString();
	}

	private void buildWhereClause(StringBuilder sb)
	{
		if (FilterByContextTerm || !string.IsNullOrEmpty(ContentTypeName) || !string.IsNullOrEmpty(ContentTypeBeginsWithId) || !string.IsNullOrEmpty(FilterField1))
		{
			string value = buildChainingFilterClauses();
			if (!string.IsNullOrEmpty(value))
			{
				sb.Append("<Where>");
				sb.Append(value);
				sb.Append("</Where>");
			}
		}
	}

	private string buildChainingFilterClauses()
	{
		StringBuilder stringBuilder = new StringBuilder();
		StringBuilder stringBuilder2 = null;
		StringBuilder stringBuilder3 = null;
		StringBuilder stringBuilder4 = null;
		StringBuilder stringBuilder5 = null;
		fixO12ContentTypeFiltering();
		if (!string.IsNullOrEmpty(ContentTypeBeginsWithId))
		{
			stringBuilder = buildFilterClause("ContentTypeId", FilterFieldQueryOperator.BeginsWith, ContentTypeBeginsWithId, "ContentTypeId", isCustomValue: false, includeChildren: false);
		}
		else if (!string.IsNullOrEmpty(ContentTypeName))
		{
			stringBuilder = buildFilterClause("ContentType", FilterFieldQueryOperator.Eq, ContentTypeName, "Text", isCustomValue: false, includeChildren: false);
		}
		if (FilterByContextTerm)
		{
			StringBuilder stringBuilder6 = buildFilterByContextTermClause();
			stringBuilder = ((stringBuilder.Length != 0) ? buildAndOrClause(stringBuilder, stringBuilder6, FilterChainingOperator.And) : stringBuilder6);
		}
		if (!string.IsNullOrEmpty(FilterField1))
		{
			try
			{
				stringBuilder3 = buildFilterClause(FilterField1, FilterOperator1, FilterValue1, FilterType1, Filter1IsCustomValue, FilterIncludeChildren1);
			}
			catch (ContentByQueryWebPartException)
			{
				stringBuilder3 = null;
			}
			if (!string.IsNullOrEmpty(FilterField2))
			{
				try
				{
					stringBuilder4 = buildFilterClause(FilterField2, FilterOperator2, FilterValue2, FilterType2, Filter2IsCustomValue, FilterIncludeChildren2);
				}
				catch (ContentByQueryWebPartException)
				{
					stringBuilder4 = null;
				}
				if (!string.IsNullOrEmpty(FilterField3))
				{
					try
					{
						stringBuilder5 = buildFilterClause(FilterField3, FilterOperator3, FilterValue3, FilterType3, Filter3IsCustomValue, FilterIncludeChildren3);
					}
					catch (ContentByQueryWebPartException)
					{
						stringBuilder5 = null;
					}
				}
			}
			if (stringBuilder3 == null)
			{
				stringBuilder2 = ((stringBuilder4 != null) ? ((stringBuilder5 == null) ? stringBuilder4 : buildAndOrClause(stringBuilder4, stringBuilder5, Filter2ChainingOperator)) : ((stringBuilder5 == null) ? new StringBuilder() : stringBuilder5));
			}
			else if (stringBuilder4 == null)
			{
				stringBuilder2 = ((stringBuilder5 == null) ? stringBuilder3 : buildAndOrClause(stringBuilder3, stringBuilder5, Filter1ChainingOperator));
			}
			else
			{
				stringBuilder2 = buildAndOrClause(stringBuilder3, stringBuilder4, Filter1ChainingOperator);
				if (stringBuilder5 != null)
				{
					stringBuilder2 = buildAndOrClause(stringBuilder2, stringBuilder5, Filter2ChainingOperator);
				}
			}
			if (string.IsNullOrEmpty(ContentTypeBeginsWithId) && string.IsNullOrEmpty(ContentTypeName) && !FilterByContextTerm)
			{
				return stringBuilder2.ToString();
			}
			stringBuilder = buildAndOrClause(stringBuilder, stringBuilder2, FilterChainingOperator.And);
		}
		return stringBuilder.ToString();
	}

	private static StringBuilder buildAndOrClause(StringBuilder condition1, StringBuilder condition2, FilterChainingOperator andOrOperator)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<");
		stringBuilder.Append(andOrOperator.ToString());
		stringBuilder.Append(">");
		stringBuilder.Append(condition1.ToString());
		stringBuilder.Append(condition2.ToString());
		stringBuilder.Append("</");
		stringBuilder.Append(andOrOperator.ToString());
		stringBuilder.Append(">");
		return stringBuilder;
	}

	private StringBuilder buildFilterClause(string filterField, FilterFieldQueryOperator filterOperator, string filterValue, string filterType, bool isCustomValue, bool includeChildren)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (filterType.Equals("TaxonomyFieldType", StringComparison.OrdinalIgnoreCase))
		{
			buildFilterClauseForSingleTaxField(stringBuilder, filterField, filterValue, isCustomValue, includeChildren);
		}
		else if (filterType.Equals("TaxonomyFieldTypeMulti", StringComparison.OrdinalIgnoreCase))
		{
			buildFilterClauseForMultiTaxField(stringBuilder, filterField, filterOperator, filterValue, isCustomValue, includeChildren);
		}
		else if (filterType.Equals("User", StringComparison.OrdinalIgnoreCase) && userLookupRegex.IsMatch(filterValue) && !userRegex.IsMatch(filterValue) && !isCustomValue)
		{
			stringBuilder.Append(buildUserInQuery(filterField, userLookupRegex.Match(filterValue).Groups[1].Value));
		}
		else
		{
			stringBuilder.Append("<");
			stringBuilder.Append(filterOperator.ToString());
			stringBuilder.Append(">");
			stringBuilder.Append(buildFieldRefElement(filterField, filterType));
			buildValueElement(stringBuilder, filterType, filterValue, isCustomValue, this);
			stringBuilder.Append("</");
			stringBuilder.Append(filterOperator.ToString());
			stringBuilder.Append(">");
		}
		return stringBuilder;
	}

	private void fixO12ContentTypeFiltering()
	{
		if (string.IsNullOrEmpty(ContentTypeName) || CurrentQueryScope() == QueryScope.List)
		{
			return;
		}
		string contentTypeId = null;
		if (!TryGetContentTypeIdFromCache(ContentTypeName, Guid.Empty, Guid.Empty, out contentTypeId))
		{
			SPWeb sPWeb = null;
			bool shouldDisposeWeb = true;
			try
			{
				sPWeb = getWeb(MakeServerRelUrl(webUrl), out shouldDisposeWeb);
				if (!TryGetContentTypeIdFromCache(ContentTypeName, (sPWeb.Site == null) ? Guid.Empty : sPWeb.Site.ID, sPWeb.ID, out contentTypeId))
				{
					SPContentType sPContentType = sPWeb.AvailableContentTypes[ContentTypeName];
					if (sPContentType != null)
					{
						contentTypeId = sPContentType.Id.ToString();
						AddContentTypeIdToCache(ContentTypeName, (sPWeb.Site == null) ? Guid.Empty : sPWeb.Site.ID, sPWeb.ID, contentTypeId);
					}
				}
			}
			finally
			{
				if (shouldDisposeWeb)
				{
					sPWeb?.Close();
				}
			}
		}
		if (!string.IsNullOrEmpty(contentTypeId))
		{
			ContentTypeBeginsWithId = contentTypeId;
			ContentTypeName = string.Empty;
		}
	}

	private string getCustomTaxValue(string filterField, string filterValue, bool includeChildren, string filterType, bool isCustom, bool operatorIsContainsAll)
	{
		string result = string.Empty;
		if (isFieldIdName(filterValue))
		{
			result = getFieldValueFromFieldName(filterValue, filterType, isCustom, this);
			return GetCachedWssIds(result, filterField, includeChildren, operatorIsContainsAll);
		}
		if (isQueryString(filterValue))
		{
			result = getItemValueFromQueryString(filterValue);
			result = getTaxFieldValueFromTaxLabel(filterField, result);
			result = GetCachedWssIds(result, filterField, includeChildren, operatorIsContainsAll);
		}
		return result;
	}

	private string getTaxFieldValueFromTaxLabel(string filterField, string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return string.Empty;
		}
		SPField field = getField(filterField);
		if (field == null)
		{
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder();
		SPSite site = SPContext.Current.Site;
		TaxonomySession taxonomySession = new TaxonomySession(site);
		if (field.Id != ContentByQueryWebPartConstants.catchAllId)
		{
			if (!(field is TaxonomyField { TermSetId: var termSetId, SspId: var sspId } taxonomyField))
			{
				return string.Empty;
			}
			TermStore termStore = null;
			try
			{
				termStore = taxonomySession.TermStores[sspId];
			}
			catch (ArgumentException)
			{
				return string.Empty;
			}
			TermSet termSet = termStore.GetTermSet(termSetId);
			if (termSet == null)
			{
				return string.Empty;
			}
			if (taxonomyField.AllowMultipleValues)
			{
				bool isKeyword = taxonomyField.IsKeyword;
				string[] array = value.Split(TaxonomyField.TaxonomyMultipleTermDelimiter);
				string[] array2 = array;
				foreach (string text in array2)
				{
					if (string.IsNullOrEmpty(text))
					{
						continue;
					}
					TermCollection termCollection = ((!isKeyword) ? termSet.GetTerms(text, trimUnavailable: true) : taxonomySession.GetTerms(text, defaultLabelOnly: true, StringMatchOption.ExactMatch, 10, trimUnavailable: true));
					foreach (Term item in termCollection)
					{
						stringBuilder.Append(text);
						stringBuilder.Append(TaxonomyField.TaxonomyGuidLabelDelimiter);
						stringBuilder.Append(item.Id.ToString());
						stringBuilder.Append(TaxonomyField.TaxonomyMultipleTermDelimiter);
					}
				}
			}
			else
			{
				TermCollection terms = termSet.GetTerms(value, trimUnavailable: true);
				foreach (Term item2 in terms)
				{
					stringBuilder.Append(value);
					stringBuilder.Append(TaxonomyField.TaxonomyGuidLabelDelimiter);
					stringBuilder.Append(item2.Id.ToString());
					stringBuilder.Append(TaxonomyField.TaxonomyMultipleTermDelimiter);
				}
			}
		}
		else
		{
			string[] array3 = value.Split(TaxonomyField.TaxonomyMultipleTermDelimiter);
			foreach (TermStore termStore2 in taxonomySession.TermStores)
			{
				string[] array4 = array3;
				foreach (string text2 in array4)
				{
					if (string.IsNullOrEmpty(text2))
					{
						continue;
					}
					TermCollection terms2 = termStore2.GetTerms(text2, trimUnavailable: true);
					foreach (Term item3 in terms2)
					{
						stringBuilder.Append(text2);
						stringBuilder.Append(TaxonomyField.TaxonomyGuidLabelDelimiter);
						stringBuilder.Append(item3.Id.ToString());
						stringBuilder.Append(TaxonomyField.TaxonomyMultipleTermDelimiter);
					}
				}
			}
		}
		return stringBuilder.ToString();
	}

	private void buildFilterClauseForSingleTaxField(StringBuilder sb, string filterField, string filterValue, bool isCustomValue, bool includeChildren)
	{
		if (isCustomValue)
		{
			filterValue = getCustomTaxValue(filterField, filterValue, includeChildren, "TaxonomyFieldType", isCustomValue, operatorIsContainsAll: false);
		}
		if (string.IsNullOrEmpty(filterValue))
		{
			filterValue = "0;";
		}
		else if (filterValue.Contains("|"))
		{
			filterValue = GetCachedWssIds(filterValue, filterField, includeChildren, isContainsAll: false);
		}
		sb.Append("<In>");
		buildFieldRefElementForTaxMultiField(sb, filterField);
		buildValueElementForWssIds(sb, filterValue);
		sb.Append("</In>");
	}

	private void buildFilterClauseForMultiTaxField(StringBuilder sb, string filterField, FilterFieldQueryOperator filterOperator, string filterValue, bool isCustomValue, bool includeChildren)
	{
		if (isCustomValue)
		{
			filterValue = getCustomTaxValue(filterField, filterValue, includeChildren, "TaxonomyFieldTypeMulti", isCustomValue, filterOperator.Equals(FilterFieldQueryOperator.ContainsAll));
		}
		if (string.IsNullOrEmpty(filterValue))
		{
			filterValue = "0;";
		}
		else if (filterValue.Contains("|"))
		{
			filterValue = GetCachedWssIds(filterValue, filterField, includeChildren, filterOperator.Equals(FilterFieldQueryOperator.ContainsAll));
		}
		if (filterOperator.Equals(FilterFieldQueryOperator.ContainsAny))
		{
			buildFilterClauseForMultiTaxFieldContainsAny(sb, filterField, filterValue);
		}
		else
		{
			if (!filterOperator.Equals(FilterFieldQueryOperator.ContainsAll))
			{
				return;
			}
			string[] array = null;
			bool flag = filterValue.Contains("^");
			array = ((!flag) ? filterValue.Split(';') : filterValue.Split('^'));
			StringBuilder stringBuilder = null;
			string[] array2 = array;
			foreach (string text in array2)
			{
				if (!string.IsNullOrEmpty(text))
				{
					StringBuilder stringBuilder2 = null;
					if (flag)
					{
						stringBuilder2 = new StringBuilder();
						buildFilterClauseForMultiTaxFieldContainsAny(stringBuilder2, filterField, text);
					}
					else
					{
						stringBuilder2 = buildSingleInQuery(filterField, text);
					}
					stringBuilder = ((stringBuilder != null) ? buildAndOrClause(stringBuilder, stringBuilder2, FilterChainingOperator.And) : stringBuilder2);
				}
			}
			if (stringBuilder != null)
			{
				sb.Append(stringBuilder.ToString());
			}
		}
	}

	private static void buildFilterClauseForMultiTaxFieldContainsAny(StringBuilder sb, string filterField, string filterValue)
	{
		sb.Append("<In>");
		buildFieldRefElementForTaxMultiField(sb, filterField);
		buildValueElementForWssIds(sb, filterValue);
		sb.Append("</In>");
	}

	private static void buildFieldRefElementForTaxMultiField(StringBuilder sb, string filterField)
	{
		sb.Append(buildFieldRefElementWithProperties(filterField, "LookupId=\"TRUE\""));
	}

	private static void buildValueElementForWssIds(StringBuilder sb, string filterValue)
	{
		string[] array = filterValue.Split(';');
		sb.Append("<Values>");
		string[] array2 = array;
		foreach (string value in array2)
		{
			if (!string.IsNullOrEmpty(value))
			{
				sb.Append("<Value Type=\"Counter\">");
				sb.Append(value);
				sb.Append("</Value>");
			}
		}
		sb.Append("</Values>");
	}

	private static void buildValueElementForWssId(StringBuilder sb, string wssId)
	{
		sb.Append("<Values>");
		sb.Append("<Value Type=\"Counter\">");
		sb.Append(wssId);
		sb.Append("</Value>");
		sb.Append("</Values>");
	}

	private static StringBuilder buildSingleInQuery(string filterField, string wssId)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<In>");
		buildFieldRefElementForTaxMultiField(stringBuilder, filterField);
		buildValueElementForWssId(stringBuilder, wssId);
		stringBuilder.Append("</In>");
		return stringBuilder;
	}

	private StringBuilder buildFilterByContextTermClause()
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (CurrentQueryScope() == QueryScope.List && filterByContextTerm)
		{
			NavigationTerm friendlyUrlTerm = TaxonomyNavigationContext.Current.FriendlyUrlTerm;
			if (friendlyUrlTerm != null)
			{
				string filterValue = friendlyUrlTerm.TaxonomyName + TaxonomyField.TaxonomyGuidLabelDelimiter + friendlyUrlTerm.Id.ToString();
				buildFilterClauseForMultiTaxField(stringBuilder, ContentByQueryWebPartConstants.catchAllId.ToString(), FilterFieldQueryOperator.ContainsAny, filterValue, isCustomValue: false, includeChildren: false);
			}
		}
		return stringBuilder;
	}

	private void buildOrderByClause(StringBuilder sb)
	{
		if (CurrentQueryScope() == QueryScope.List && string.IsNullOrEmpty(ContentTypeName) && string.IsNullOrEmpty(GroupBy) && string.IsNullOrEmpty(ContentTypeBeginsWithId) && string.IsNullOrEmpty(FilterField1) && fieldStringEqualToNameOrId(SortBy, ContentByQueryWebPartConstants.createdColumnName, SPBuiltInFieldId.Created) && SortByDirection == SortDirection.Desc)
		{
			sb.Append(ContentIterator.ItemEnumerationOrderByIDDesc);
			return;
		}
		sb.Append("<OrderBy>");
		if (groupingMode == Grouping.Field)
		{
			sb.Append(buildFieldRefElement(GroupBy, GroupByFieldType, GroupByDirection));
		}
		else if (groupingMode == Grouping.Site)
		{
			sb.Append(buildProjectPropertyElement("Title", GroupByDirection));
		}
		if (!string.IsNullOrEmpty(SortBy) && string.Compare(SortBy, GroupBy, StringComparison.OrdinalIgnoreCase) != 0)
		{
			string correctFormatForFieldRef = getCorrectFormatForFieldRef(SortBy);
			if (!string.IsNullOrEmpty(correctFormatForFieldRef))
			{
				sb.Append(buildFieldRefElement(correctFormatForFieldRef, SortByFieldType, SortByDirection));
			}
		}
		sb.Append("</OrderBy>");
	}

	private static string buildFieldRefElement(string fieldRefName)
	{
		return buildFieldRefElementWithProperties(fieldRefName, "");
	}

	private static string buildFieldRefElement(string fieldRefName, string fieldType)
	{
		if (fieldType.Equals("TaxonomyFieldType") || fieldType.Equals("TaxonomyFieldTypeMulti"))
		{
			fieldType = "Lookup";
		}
		return buildFieldRefElementWithProperties(fieldRefName, "Nullable=\"True\" Type=\"" + fieldType + "\"");
	}

	private static string buildFieldRefElement(string fieldRefName, string fieldType, SortDirection dir)
	{
		if (fieldType.Equals("TaxonomyFieldType") || fieldType.Equals("TaxonomyFieldTypeMulti"))
		{
			fieldType = "Lookup";
		}
		return buildFieldRefElementWithProperties(fieldRefName, "Nullable=\"True\" Type=\"" + fieldType + "\" Ascending=\"" + buildAscendingAttribute(dir) + "\"");
	}

	private static string buildFieldRefElementWithProperties(string fieldRefName, string properties)
	{
		if (fieldRefName.Contains("-"))
		{
			try
			{
				Guid guid = new Guid(fieldRefName);
				return "<FieldRef ID=\"" + guid.ToString("B") + "\" " + properties + "/>";
			}
			catch (FormatException)
			{
			}
		}
		return "<FieldRef Name=\"" + fieldRefName + "\" " + properties + "/>";
	}

	private static bool fieldStringEqualToNameOrId(string fieldString, string fieldName, Guid fieldId)
	{
		if (fieldString.Contains("-"))
		{
			try
			{
				Guid guid = new Guid(fieldString);
				return guid == fieldId;
			}
			catch (FormatException)
			{
			}
		}
		return fieldString == fieldName;
	}

	private static string buildProjectPropertyElement(string projectPropertyName)
	{
		return "<ProjectProperty Name=\"" + projectPropertyName + "\"/>";
	}

	private static string buildProjectPropertyElement(string projectPropertyName, SortDirection dir)
	{
		return "<ProjectProperty Name=\"" + projectPropertyName + "\" Ascending=\"" + buildAscendingAttribute(dir) + "\" />";
	}

	private void buildValueElement(StringBuilder sb, string type, string value, bool isCustom, ContentByQueryWebPart cbq)
	{
		sb.Append("<Value Type=\"");
		sb.Append(type);
		sb.Append("\">");
		if (userRegex.IsMatch(value))
		{
			value = userRegex.Replace(value, "<UserID/>");
		}
		else if (todayRegex.IsMatch(value))
		{
			string text = todayRegex.Replace(value, "");
			if (string.IsNullOrEmpty(text))
			{
				value = todayRegex.Replace(value, "<Today/>");
			}
			else
			{
				if (text.StartsWith("+", StringComparison.Ordinal))
				{
					text = text.Substring(1);
				}
				value = todayRegex.Replace(value, "<Today OffsetDays=\"" + text + "\"/>");
			}
		}
		else
		{
			if (isFieldIdName(value))
			{
				value = getFieldValueFromFieldName(value, type, isCustom, cbq);
			}
			else if (isQueryString(value))
			{
				value = getItemValueFromQueryString(value);
				if (string.Compare(type, "DateTime", StringComparison.OrdinalIgnoreCase) == 0)
				{
					try
					{
						DateTime dtValue = DateTime.Parse(value, CultureInfo.CurrentCulture);
						value = SPUtility.CreateISO8601DateTimeFromSystemDateTime(dtValue);
					}
					catch (ArgumentNullException)
					{
						value = string.Empty;
					}
					catch (FormatException)
					{
						value = string.Empty;
					}
				}
			}
			else if (string.Compare(type, "DateTime", StringComparison.OrdinalIgnoreCase) == 0)
			{
				try
				{
					double value2 = Convert.ToDouble(value, CultureInfo.InvariantCulture);
					DateTime dtValue2 = DateTime.Now.AddDays(value2);
					value = SPUtility.CreateISO8601DateTimeFromSystemDateTime(dtValue2);
				}
				catch (FormatException)
				{
					try
					{
						DateTime dtValue3 = SPUtility.CreateSystemDateTimeFromXmlDataDateTimeFormat(value);
						value = SPUtility.CreateISO8601DateTimeFromSystemDateTime(dtValue3);
					}
					catch
					{
						value = string.Empty;
					}
				}
				catch (OverflowException)
				{
					value = string.Empty;
				}
				catch (ArgumentOutOfRangeException)
				{
					value = string.Empty;
				}
			}
			else
			{
				value = ContentByQueryToolPart.getFilterDisplayValue(value, type);
			}
			value = SPHttpUtility.HtmlEncode(value);
		}
		sb.Append(value);
		sb.Append("</Value>");
	}

	internal static bool isQueryString(string value)
	{
		if (value != null)
		{
			return queryStringRegex.IsMatch(value.Trim());
		}
		return false;
	}

	private static bool isFieldIdName(string fieldIdName)
	{
		if (fieldIdName != null)
		{
			if (!fieldIdNameRegex.IsMatch(fieldIdName.Trim()))
			{
				return ContentByQueryWebPartConstants.pageFieldValueRegex.IsMatch(fieldIdName.Trim());
			}
			return true;
		}
		return false;
	}

	private static string getItemValueFromQueryString(string query)
	{
		string itemName = string.Empty;
		return getItemValueFromQueryString(query, out itemName);
	}

	private static string getItemValueFromQueryString(string query, out string itemName)
	{
		itemName = queryStringRegex.Match(query.Trim()).Groups[regexItemName].Value.Trim();
		itemName = SPHttpUtility.UrlKeyValueDecode(itemName);
		NameValueCollection queryString = HttpContext.Current.Request.QueryString;
		string[] allKeys = queryString.AllKeys;
		bool flag = true;
		int num = 0;
		int num2 = allKeys.Length;
		while (flag && num < num2)
		{
			if (allKeys[num].Equals(itemName, StringComparison.OrdinalIgnoreCase))
			{
				flag = false;
			}
			num = checked(num + 1);
		}
		if (flag)
		{
			throw new ContentByQueryWebPartException(string.Empty);
		}
		return queryString.Get(itemName) ?? string.Empty;
	}

	private string getFieldValueFromFieldName(string fieldIdName, string type, bool isCustom, ContentByQueryWebPart cbq)
	{
		string text;
		string fieldName;
		string strA;
		if (!fieldIdNameRegex.IsMatch(fieldIdName))
		{
			SPField fieldFromPageFieldName = ContentByQueryToolPart.getFieldFromPageFieldName(fieldIdName, type, isCustom, cbq);
			text = fieldFromPageFieldName.Id.ToString();
			fieldName = fieldFromPageFieldName.InternalName;
			strA = fieldFromPageFieldName.TypeAsString;
		}
		else
		{
			text = fieldIdNameRegex.Match(fieldIdName).Groups[regexFieldId].Value;
			fieldName = fieldIdNameRegex.Match(fieldIdName).Groups[regexFieldName].Value;
			strA = fieldIdNameRegex.Match(fieldIdName).Groups[regexFieldType].Value;
		}
		SPListItem listItem = SPContext.Current.ListItem;
		ICachedListItem cachedListItem;
		if (listItem != null)
		{
			SPFieldCollection fields = listItem.Fields;
			if (!fields.ContainsField(fieldName))
			{
				throw new ContentByQueryWebPartException(string.Empty);
			}
			cachedListItem = ConsoleUtilities.ContextualListItemCached;
		}
		else
		{
			cachedListItem = CachedListItemOfPage;
		}
		string text2 = string.Empty;
		object obj;
		if (cachedListItem != null)
		{
			obj = cachedListItem.GetFieldContents(text, refetchIfFieldNotFound: true);
		}
		else
		{
			SPListItem listItemOfPage = ListItemOfPage;
			obj = listItemOfPage[new Guid(text)];
		}
		if (obj != null)
		{
			if (string.Compare(strA, "DateTime", StringComparison.OrdinalIgnoreCase) == 0)
			{
				try
				{
					DateTime dtValue = DateTime.Parse(obj.ToString(), CultureInfo.CurrentCulture);
					text2 = SPUtility.CreateISO8601DateTimeFromSystemDateTime(dtValue);
				}
				catch (ArgumentNullException)
				{
					text2 = string.Empty;
				}
				catch (FormatException)
				{
					text2 = string.Empty;
				}
			}
			else if (string.Compare(strA, "User", StringComparison.OrdinalIgnoreCase) != 0)
			{
				text2 = ((string.Compare(strA, "Lookup", StringComparison.OrdinalIgnoreCase) == 0) ? getStrippedValueOfSingleLookupField(obj.ToString()) : ((string.Compare(strA, "LookupMulti", StringComparison.OrdinalIgnoreCase) == 0) ? getStrippedValueOfMultiLookupField(obj.ToString()) : ((string.Compare(strA, "Boolean", StringComparison.OrdinalIgnoreCase) != 0) ? obj.ToString() : (obj.ToString().Equals("true", StringComparison.OrdinalIgnoreCase) ? "1" : "0"))));
			}
			else
			{
				string text3 = obj.ToString();
				int num = text3.IndexOf("#", StringComparison.Ordinal);
				text2 = ((num == -1) ? text3 : text3.Substring(checked(num + 1)));
			}
		}
		return text2 ?? string.Empty;
	}

	private static string buildAscendingAttribute(SortDirection sortDirection)
	{
		CultureInfo currentCulture = Thread.CurrentThread.CurrentCulture;
		if (sortDirection == SortDirection.Asc)
		{
			return true.ToString().ToUpper(currentCulture);
		}
		return false.ToString().ToUpper(currentCulture);
	}

	private void RenameCorrectedFieldReferenceColumns()
	{
		foreach (KeyValuePair<string, string> correctedFieldReference in correctedFieldReferences)
		{
			RenameColumn(correctedFieldReference.Value, correctedFieldReference.Key);
		}
	}

	private void RenameColumns()
	{
		if (!string.IsNullOrEmpty(DataColumnRenames))
		{
			string[] array = DataColumnRenames.Split(';');
			foreach (string text in array)
			{
				string[] array2 = text.Split(',');
				if (array2.Length == 2)
				{
					string originalName = array2[0];
					string newName = array2[1];
					RenameColumn(originalName, newName);
				}
			}
		}
		RenameColumn(ContentByQueryWebPartConstants.titleColumnId, ContentByQueryWebPartConstants.titleColumnName);
		RenameColumn(ContentByQueryWebPartConstants.fileRefColumnId, ContentByQueryWebPartConstants.fileRefColumnName);
		RenameColumn(ContentByQueryWebPartConstants.idColumnId, ContentByQueryWebPartConstants.idColumnName);
		RenameColumn(ContentByQueryWebPartConstants.modifiedColumnId, ContentByQueryWebPartConstants.modifiedColumnName);
		RenameColumn(ContentByQueryWebPartConstants.authorColumnId, ContentByQueryWebPartConstants.authorColumnName);
		RenameColumn(ContentByQueryWebPartConstants.editorColumnId, ContentByQueryWebPartConstants.editorColumnName);
		RenameColumn(ContentByQueryWebPartConstants.createdColumnId, ContentByQueryWebPartConstants.createdColumnName);
	}

	private void RenameColumn(string originalName, string newName)
	{
		if (originalName == GroupBy)
		{
			CopyColumn(originalName, newName);
		}
		else if (!Data.Columns.Contains(newName) && DataContainsColumn(originalName, correctedFieldReferences.ContainsKey(originalName) ? correctedFieldReferences[originalName] : null, out originalName))
		{
			Data.Columns[originalName].ColumnName = newName;
			addedViewFields[newName] = addedViewFields[originalName];
			addedViewFields.Remove(originalName);
		}
	}

	private void CopyColumn(string originalName, string newName)
	{
		if (Data.Columns.Contains(newName) || !Data.Columns.Contains(originalName))
		{
			return;
		}
		DataColumn dataColumn = Data.Columns[originalName];
		Data.Columns.Add(newName, dataColumn.DataType);
		foreach (DataRow row in Data.Rows)
		{
			row[newName] = row[originalName];
		}
		addedViewFields[newName] = addedViewFields[originalName];
	}

	private static string getStrippedValueOfTaxonomyMultiValueField(string unstrippedValue)
	{
		if (string.IsNullOrEmpty(unstrippedValue))
		{
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder();
		string[] array = unstrippedValue.Split(';');
		string[] array2 = array;
		foreach (string text in array2)
		{
			if (!string.IsNullOrEmpty(text))
			{
				string[] array3 = text.Split('|');
				stringBuilder.Append(array3[0]);
				stringBuilder.Append(";");
			}
		}
		return stringBuilder.ToString();
	}

	private static string getStrippedValueOfSingleLookupField(string unstrippedValue)
	{
		if (string.IsNullOrEmpty(unstrippedValue))
		{
			return string.Empty;
		}
		int num = unstrippedValue.IndexOf("#", StringComparison.Ordinal);
		if (num != -1)
		{
			unstrippedValue = unstrippedValue.Substring(checked(num + 1));
		}
		return unstrippedValue;
	}

	private static string getStrippedValueOfMultiLookupField(string unstrippedValue)
	{
		if (string.IsNullOrEmpty(unstrippedValue))
		{
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder();
		string[] array = unstrippedValue.Split(';');
		for (int i = 0; i < array.Length; i = checked(i + 2))
		{
			if (i != 0)
			{
				stringBuilder.Append("; ");
			}
			stringBuilder.Append(getStrippedValueOfSingleLookupField(array[i]));
		}
		return stringBuilder.ToString();
	}

	private void AddContentQueryData()
	{
		checked
		{
			foreach (DataColumn column in Data.Columns)
			{
				switch (addedViewFields[column.ColumnName] as string)
				{
				case "Lookup":
				case "File":
				case "User":
				case "Calculated":
					foreach (DataRow row in Data.Rows)
					{
						row[column.ColumnName] = getStrippedValueOfSingleLookupField(row[column.ColumnName].ToString());
					}
					break;
				case "LookupMulti":
					foreach (DataRow row2 in Data.Rows)
					{
						row2[column.ColumnName] = getStrippedValueOfMultiLookupField(row2[column.ColumnName].ToString());
					}
					break;
				case "Boolean":
					foreach (DataRow row3 in Data.Rows)
					{
						string strA = row3[column.ColumnName].ToString();
						if (string.CompareOrdinal(strA, "1") == 0)
						{
							row3[column.ColumnName] = Resources.GetString("CbqTrue");
						}
						else
						{
							row3[column.ColumnName] = Resources.GetString("CbqFalse");
						}
					}
					break;
				case "TaxonomyFieldType":
					foreach (DataRow row4 in Data.Rows)
					{
						string text = row4[column.ColumnName].ToString();
						int num = text.IndexOf("|", StringComparison.Ordinal);
						if (num != -1)
						{
							row4[column.ColumnName] = text.Substring(0, num);
							continue;
						}
						int num2 = text.IndexOf(";#", StringComparison.Ordinal);
						if (num2 != -1)
						{
							row4[column.ColumnName] = text.Substring(num2 + 2);
						}
					}
					break;
				case "TaxonomyFieldTypeMulti":
					foreach (DataRow row5 in Data.Rows)
					{
						string unstrippedValue = row5[column.ColumnName].ToString();
						row5[column.ColumnName] = getStrippedValueOfTaxonomyMultiValueField(unstrippedValue);
					}
					break;
				}
			}
			if (Data.Columns.Contains(groupBy))
			{
				foreach (DataRow row6 in Data.Rows)
				{
					string text2 = row6[groupBy].ToString();
					int num3 = text2.IndexOf("#", StringComparison.Ordinal);
					if (num3 != -1)
					{
						row6[groupBy] = text2.Substring(num3 + 1);
					}
				}
			}
			DefaultMappingForRSS();
			PreProcessOnPreviewColumn();
			PreProcessForDocumentIconAndOnClickAttribute();
			RenameCorrectedFieldReferenceColumns();
			if (!string.IsNullOrEmpty(DataColumnRenames))
			{
				RenameColumns();
				DefaultO12DataViewMapping();
			}
			else
			{
				DataViewMapping();
			}
			if (!Data.Columns.Contains("Style"))
			{
				Data.Columns.Add("Style", typeof(string));
				foreach (DataRow row7 in Data.Rows)
				{
					row7["Style"] = ItemStyle;
				}
			}
			if (!Data.Columns.Contains("GroupStyle"))
			{
				Data.Columns.Add("GroupStyle", typeof(string));
				foreach (DataRow row8 in Data.Rows)
				{
					row8["GroupStyle"] = GroupStyle;
				}
			}
			if (Data.Columns.Contains("__begincolumn") || Data.Columns.Contains("__begingroup"))
			{
				return;
			}
			CalcNumGroups();
			Data.Columns.Add("__begincolumn", typeof(bool));
			Data.Columns.Add("__begingroup", typeof(bool));
			string text3 = "";
			string strB = null;
			bool flag = true;
			int num4 = 0;
			int num5 = 0;
			int num6 = 1;
			foreach (DataRow row9 in Data.Rows)
			{
				bool flag2 = false;
				bool flag3 = false;
				if (groupingMode != Grouping.None)
				{
					if (flag)
					{
						flag2 = true;
						strB = row9[GroupBy].ToString();
					}
					else
					{
						text3 = row9[GroupBy].ToString();
						if (string.Compare(text3, strB, StringComparison.OrdinalIgnoreCase) != 0)
						{
							flag2 = true;
						}
						strB = text3;
					}
				}
				if (DisplayColumns > 1)
				{
					if (groupingMode == Grouping.None)
					{
						num4++;
						if (flag)
						{
							flag3 = true;
							num6 = 1;
						}
						else if (num4 > getNumNodesForColumn(num6, Data.Rows.Count))
						{
							flag3 = true;
							num6++;
							num4 = 1;
						}
					}
					else if (flag2)
					{
						num5++;
						if (flag)
						{
							flag3 = true;
							num6 = 1;
						}
						if (num5 > getNumGroupsForColumn(num6))
						{
							flag3 = true;
							num6++;
							num5 = 1;
						}
					}
				}
				else if (flag)
				{
					flag3 = true;
				}
				row9["__begingroup"] = flag2;
				row9["__begincolumn"] = flag3;
				flag = false;
			}
		}
	}

	private void AddViewFieldsFromOverride()
	{
		using StringReader input = new StringReader(string.Format(CultureInfo.InvariantCulture, "<r>{0}</r>", new object[1] { ViewFieldsOverride }));
		using XmlReader xmlReader = XmlReader.Create(input);
		if (!xmlReader.ReadToFollowing("FieldRef"))
		{
			return;
		}
		do
		{
			string attribute = xmlReader.GetAttribute("ID");
			if (string.IsNullOrEmpty(attribute))
			{
				attribute = xmlReader.GetAttribute("Name");
			}
			if (string.IsNullOrEmpty(attribute))
			{
				continue;
			}
			string text = xmlReader.GetAttribute("Type");
			if (text.Equals("Lookup", StringComparison.OrdinalIgnoreCase))
			{
				SPField field = getField(attribute);
				if (field != null)
				{
					text = ((!(field.Id != ContentByQueryWebPartConstants.catchAllId)) ? "TaxonomyFieldTypeMulti" : field.TypeAsString);
				}
			}
			addedViewFields.Add(attribute, string.IsNullOrEmpty(text) ? null : text);
		}
		while (xmlReader.ReadToNextSibling("FieldRef"));
	}

	internal void AddViewFieldsForRSS()
	{
		if (addedViewFields.Count == 0)
		{
			if (!string.IsNullOrEmpty(ViewFieldsOverride))
			{
				AddViewFieldsFromOverride();
				return;
			}
			buildViewFieldsElements();
			AddViewFieldsFromDataMappings();
		}
	}

	private void AddViewFieldsFromDataMappings()
	{
		string[] array = DataMappings.Split('|');
		string[] array2 = array;
		foreach (string text in array2)
		{
			if (string.IsNullOrEmpty(text))
			{
				continue;
			}
			string[] array3 = text.Split(':');
			if (string.IsNullOrEmpty(array3[0]) || string.IsNullOrEmpty(array3[1]))
			{
				continue;
			}
			string[] array4 = array3[1].Split(';');
			string[] array5 = array4;
			foreach (string text2 in array5)
			{
				string[] array6 = text2.Split(',');
				if (array6.Length >= 3)
				{
					string key = array6[0];
					string key2 = array6[1];
					string value = array6[2];
					if (CurrentQueryScope() == QueryScope.List && !addedViewFields.ContainsKey(key2))
					{
						addedViewFields.Add(key2, value);
					}
					else if (CurrentQueryScope() != QueryScope.List && !addedViewFields.ContainsKey(key))
					{
						addedViewFields.Add(key, value);
					}
				}
			}
		}
	}

	private void DefaultMappingForRSS()
	{
		string validColumnReference = null;
		bool flag = !Data.Columns.Contains("PubDate") && DataContainsColumn(ContentByQueryWebPartConstants.modifiedColumnId, ContentByQueryWebPartConstants.modifiedColumnName, out validColumnReference);
		string validColumnReference2 = null;
		string validColumnReference3 = null;
		bool flag2 = DataContainsColumn(ContentByQueryWebPartConstants.fileTypeColumnId, ContentByQueryWebPartConstants.fileTypeColumnName, out validColumnReference2) && DataContainsColumn(ContentByQueryWebPartConstants.fileSizeColumnId, ContentByQueryWebPartConstants.fileSizeColumnName, out validColumnReference3);
		if (flag)
		{
			Data.Columns.Add("PubDate", typeof(string));
		}
		if (flag2)
		{
			Data.Columns.Add("FileExtension");
			Data.Columns.Add("FileSize");
		}
		if (!flag && !flag2)
		{
			return;
		}
		SPTimeZone timeZone = SPContext.Current.Web.RegionalSettings.TimeZone;
		foreach (DataRow row in Data.Rows)
		{
			if (flag)
			{
				string value = (string)row[validColumnReference];
				row["PubDate"] = timeZone.LocalTimeToUTC(Convert.ToDateTime(value, CultureInfo.InvariantCulture)).ToString("r", CultureInfo.InvariantCulture);
			}
			if (flag2)
			{
				string value2 = row[validColumnReference2] as string;
				row["FileExtension"] = value2;
				row["FileSize"] = ((row[validColumnReference3] is DBNull) ? string.Empty : ((string)row[validColumnReference3]));
			}
		}
	}

	private void PreProcessOnPreviewColumn()
	{
		string validColumnReference = null;
		string validColumnReference2 = null;
		if (!DataContainsColumn(ContentByQueryWebPartConstants.previewColumnId, ContentByQueryWebPartConstants.previewColumnName, out validColumnReference) || !DataContainsColumn(ContentByQueryWebPartConstants.fileRefColumnId, ContentByQueryWebPartConstants.fileRefColumnName, out validColumnReference2))
		{
			return;
		}
		foreach (DataRow row in Data.Rows)
		{
			string text = row[validColumnReference2] as string;
			string text2 = row[validColumnReference] as string;
			if (!string.IsNullOrEmpty(text2) && !string.IsNullOrEmpty(text) && text2.Contains(".") && text.Contains("/"))
			{
				row[validColumnReference] = getImageThumbnailFromFileRef(text, text2);
			}
		}
	}

	private static string getImageThumbnailFromFileRef(string fileRef, string fileName)
	{
		StringBuilder stringBuilder = new StringBuilder();
		int length = fileRef.LastIndexOf("/", StringComparison.OrdinalIgnoreCase);
		stringBuilder.Append(fileRef.Substring(0, length));
		stringBuilder.Append("/");
		stringBuilder.Append("_t");
		stringBuilder.Append("/");
		length = fileName.LastIndexOf('.');
		stringBuilder.Append(fileName.Substring(0, length));
		stringBuilder.Append('_');
		stringBuilder.Append(fileName.Substring(checked(length + 1)));
		stringBuilder.Append(fileName.Substring(length));
		return CommonUtilities.EnsureUrlStartsWithSlash(stringBuilder.ToString());
	}

	private void PreProcessForDocumentIconAndOnClickAttribute()
	{
		bool flag = !Data.Columns.Contains("DocumentIconImageUrl");
		if (flag)
		{
			Data.Columns.Add("DocumentIconImageUrl", typeof(string));
		}
		bool flag2 = ItemsHaveStreams && !Data.Columns.Contains("OnClickForWebRendering");
		string strDefaultItemOpen = "0";
		if (flag2)
		{
			Data.Columns.Add("OnClickForWebRendering", typeof(string));
			try
			{
				if (SPContext.Current.Site.BrowserDocumentsEnabled)
				{
					strDefaultItemOpen = "1";
				}
			}
			catch (NullReferenceException)
			{
			}
		}
		if (!flag && !flag2)
		{
			return;
		}
		SPWeb web = null;
		try
		{
			web = SPContext.Current.Web;
		}
		catch (NullReferenceException)
		{
		}
		string validColumnReference = null;
		DataContainsColumn(ContentByQueryWebPartConstants.fsobjTypeColumnId, ContentByQueryWebPartConstants.fsobjTypeColumnName, out validColumnReference);
		string validColumnReference2 = null;
		DataContainsColumn(ContentByQueryWebPartConstants.fileRefColumnId, ContentByQueryWebPartConstants.fileRefColumnName, out validColumnReference2);
		string validColumnReference3 = null;
		DataContainsColumn(ContentByQueryWebPartConstants.progIdColumnId, ContentByQueryWebPartConstants.progIdColumnName, out validColumnReference3);
		string validColumnReference4 = null;
		DataContainsColumn(ContentByQueryWebPartConstants.permMaskColumnId, ContentByQueryWebPartConstants.permMaskColumnName, out validColumnReference4);
		if (!flag2 && !flag)
		{
			return;
		}
		foreach (DataRow row in Data.Rows)
		{
			SetDocumentIconUrlAndOnClickString(web, row, strDefaultItemOpen, flag, flag2, validColumnReference2, validColumnReference3, validColumnReference, validColumnReference4);
		}
	}

	private void SetDocumentIconUrlAndOnClickString(SPWeb web, DataRow row, string strDefaultItemOpen, bool setDocIcon, bool setOnClick, string fileRefColumnRef, string progIdColumnRef, string fsobjTypeColumnRef, string permMaskColumnRef)
	{
		string text = string.Empty;
		string text2 = string.Empty;
		string text3 = string.Empty;
		string text4 = string.Empty;
		if (web != null && !string.IsNullOrEmpty(fileRefColumnRef) && !string.IsNullOrEmpty(progIdColumnRef))
		{
			text3 = row[fileRefColumnRef] as string;
			text4 = row[progIdColumnRef] as string;
			if (setDocIcon)
			{
				text = SPUtility.MapToIcon(web, text3, text4);
			}
			if (setOnClick)
			{
				text2 = SPUtility.MapToControl(web, text3, text4);
			}
		}
		if (setDocIcon)
		{
			string layoutsFileUrl = SiteAdminUrls.GetLayoutsFileUrl("IMAGES/ICGEN.gif", localized: false, relativeToCurrentWeb: false);
			string text5;
			if (!string.IsNullOrEmpty(text))
			{
				text5 = SiteAdminUrls.GetLayoutsFileUrl("IMAGES/" + text, localized: false, relativeToCurrentWeb: false);
				string text6 = (string.IsNullOrEmpty(fsobjTypeColumnRef) ? null : (row[fsobjTypeColumnRef] as string));
				if (!string.IsNullOrEmpty(text6) && text6.Equals("1", StringComparison.Ordinal) && text5.Equals(layoutsFileUrl, StringComparison.OrdinalIgnoreCase))
				{
					row["DocumentIconImageUrl"] = SiteAdminUrls.GetLayoutsFileUrl("IMAGES/FOLDER.gif", localized: false, relativeToCurrentWeb: false);
					return;
				}
			}
			else
			{
				text5 = layoutsFileUrl;
			}
			row["DocumentIconImageUrl"] = text5;
		}
		if (setOnClick && web != null && !string.IsNullOrEmpty(permMaskColumnRef) && !string.IsNullOrEmpty(text2) && !string.IsNullOrEmpty(text3) && text4 != null)
		{
			string strParam = row[permMaskColumnRef] as string;
			StringBuilder stringBuilder = new StringBuilder("DispEx(this, event, 'TRUE', 'FALSE', 'FALSE', ", 400);
			stringBuilder.Append(StrJScriptParameter(text2, addTrailingComma: true));
			stringBuilder.Append(StrJScriptParameter(strDefaultItemOpen, addTrailingComma: true));
			stringBuilder.Append(StrJScriptParameter(text2, addTrailingComma: true));
			stringBuilder.Append(StrJScriptParameter("", addTrailingComma: true));
			stringBuilder.Append(StrServerFileRedirectParam(web, text3, text4));
			stringBuilder.Append(StrJScriptParameter("", addTrailingComma: true));
			stringBuilder.Append(StrJScriptParameter((web.CurrentUser == null) ? "" : Convert.ToString(web.CurrentUser.ID, CultureInfo.InvariantCulture), addTrailingComma: true));
			stringBuilder.Append(StrJScriptParameter("0", addTrailingComma: true));
			stringBuilder.Append(StrJScriptParameter("0", addTrailingComma: true));
			stringBuilder.Append(StrJScriptParameter(strParam, addTrailingComma: false));
			stringBuilder.Append("); return false;");
			string text7 = stringBuilder.ToString();
			if (CurrentQueryScope() == QueryScope.List || text7.ToUpperInvariant().Contains("XLVIEWER.ASPX") || text7.ToUpperInvariant().Contains("VISIOWEBACCESS.ASPX"))
			{
				row["OnClickForWebRendering"] = stringBuilder.ToString();
			}
		}
	}

	private static string StrJScriptParameter(string strParam, bool addTrailingComma)
	{
		string text = "'" + SPHttpUtility.EcmaScriptStringLiteralEncode(strParam) + "'";
		if (addTrailingComma)
		{
			return text + ", ";
		}
		return text;
	}

	private string StrServerFileRedirectParam(SPWeb web, string strUrl, string strProgId)
	{
		if (strUrl[0] != '/')
		{
			strUrl = '/' + strUrl;
		}
		string text = SPUtility.MapToServerFileRedirect(web, strUrl, strProgId);
		if (!string.IsNullOrEmpty(WebUrl) && !string.IsNullOrEmpty(text))
		{
			string replacement = MakeServerRelUrl(WebUrl);
			string pattern = SPEncode.UrlEncodeAsUrl(web.Url + '/');
			Regex regex = new Regex(pattern);
			text = regex.Replace(text, replacement, 1);
		}
		return "'1" + SPHttpUtility.EcmaScriptStringLiteralEncode(text) + "', ";
	}

	private void DefaultO12DataViewMapping()
	{
		DataViewMapFileRefColumn();
		string validColumnReference = null;
		bool flag = DataContainsColumn(ContentByQueryWebPartConstants.rollupImageColumnId, ContentByQueryWebPartConstants.rollupImageColumnName, out validColumnReference);
		if (!Data.Columns.Contains("ImageUrl") && !Data.Columns.Contains("ImageUrlAltText") && flag)
		{
			Data.Columns.Add("ImageUrl", typeof(string));
			Data.Columns.Add("ImageUrlAltText", typeof(string));
			foreach (DataRow row in Data.Rows)
			{
				string inputHtml = row[validColumnReference].ToString();
				ImageFieldValue imageFieldValue = new ImageFieldValue(inputHtml);
				row["ImageUrl"] = imageFieldValue.ImageUrl;
				row["ImageUrlAltText"] = imageFieldValue.AlternateText;
			}
		}
		else if (!Data.Columns.Contains("ImageUrl") && flag)
		{
			Data.Columns.Add("ImageUrl", typeof(string));
			foreach (DataRow row2 in Data.Rows)
			{
				string inputHtml2 = row2[validColumnReference].ToString();
				ImageFieldValue imageFieldValue2 = new ImageFieldValue(inputHtml2);
				row2["ImageUrl"] = imageFieldValue2.ImageUrl;
			}
		}
		string validColumnReference2 = null;
		if (DataContainsColumn(ContentByQueryWebPartConstants.descriptionColumnId, ContentByQueryWebPartConstants.descriptionColumnName, out validColumnReference2))
		{
			CopyColumn("Comments", "Description");
		}
	}

	private void DataViewMapping()
	{
		if (string.IsNullOrEmpty(DataMappings))
		{
			return;
		}
		string[] array = DataMappings.Split('|');
		checked
		{
			for (int i = 0; i < array.Length; i++)
			{
				if (string.IsNullOrEmpty(array[i]))
				{
					continue;
				}
				string[] array2 = array[i].Split(':');
				string text = array2[0];
				string text2 = array2[1];
				Hashtable hashtable = new Hashtable();
				if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(text2))
				{
					continue;
				}
				bool flag = false;
				if (!Data.Columns.Contains(text))
				{
					Data.Columns.Add(text, typeof(string));
					flag = true;
				}
				foreach (DataRow row in Data.Rows)
				{
					bool flag2 = false;
					int num = 0;
					string text3 = string.Empty;
					string empty = string.Empty;
					string text4 = string.Empty;
					string text5 = string.Empty;
					string[] array3 = text2.Split(';');
					while (!flag2 && num < array3.Length)
					{
						if (!string.IsNullOrEmpty(array3[num]))
						{
							string[] array4 = array3[num].Split(',');
							empty = array4[0];
							text4 = array4[1];
							text5 = array4[2];
							text3 = empty;
							if (Data.Columns.Contains(text3) && !string.IsNullOrEmpty(row[text3] as string))
							{
								flag2 = true;
							}
							else if (Data.Columns.Contains(text4) && !string.IsNullOrEmpty(row[text4] as string))
							{
								flag2 = true;
								text3 = text4;
							}
						}
						num++;
					}
					if (!flag2)
					{
						continue;
					}
					flag = false;
					if (!hashtable.ContainsKey(text5))
					{
						hashtable.Add(text5, 0);
					}
					if ("LinkUrl".Equals(text) && "FileRef".Equals(text4))
					{
						string fileRef = row[text3].ToString();
						fileRef = convertFileRefToUrl(fileRef);
						fileRef = SPContext.Current.Site.MakeFullUrl("/" + fileRef);
						row[text] = fileRef;
					}
					else if ("ImageUrl".Equals(text))
					{
						if ("Image".Equals(text5))
						{
							if (!Data.Columns.Contains("ImageUrlAltText"))
							{
								Data.Columns.Add("ImageUrlAltText", typeof(string));
							}
							string inputHtml = row[text3].ToString();
							ImageFieldValue imageFieldValue = new ImageFieldValue(inputHtml);
							row[text] = imageFieldValue.ImageUrl;
							if (string.IsNullOrEmpty(row["ImageUrlAltText"] as string))
							{
								row["ImageUrlAltText"] = imageFieldValue.AlternateText;
							}
						}
						else
						{
							string fileRef2 = row[text3].ToString();
							fileRef2 = convertFileRefToUrl(fileRef2);
							if (SPUrlUtility.IsUrlRelative(fileRef2) && !fileRef2.StartsWith("/", StringComparison.OrdinalIgnoreCase))
							{
								fileRef2 = SPContext.Current.Site.MakeFullUrl("/" + fileRef2);
							}
							row[text] = fileRef2;
						}
					}
					else
					{
						row[text] = row[text3];
					}
				}
				if (flag)
				{
					Data.Columns.Remove(text);
				}
				else
				{
					dataMappingFieldsForXSLT[text] = hashtable;
				}
			}
			DataViewMapFileRefColumn();
		}
	}

	private static string convertFileRefToUrl(string fileRef)
	{
		return Regex.Replace(fileRef, "^[0-9]+;#", "");
	}

	private int getNumNodesForColumn(int columnNumber, int totalNumNodes)
	{
		if (nodesPerCol == -1)
		{
			nodesPerCol = Math.DivRem(totalNumNodes, DisplayColumns, out nodesPerColRemainder);
		}
		if (columnNumber <= nodesPerColRemainder)
		{
			return checked(nodesPerCol + 1);
		}
		return nodesPerCol;
	}

	private int getNumGroupsForColumn(int columnNumber)
	{
		if (groupsPerCol == -1)
		{
			groupsPerCol = Math.DivRem(numberOfListGroups, DisplayColumns, out groupsPerColRemainder);
		}
		if (columnNumber <= groupsPerColRemainder)
		{
			return checked(groupsPerCol + 1);
		}
		return groupsPerCol;
	}

	private void CalcNumGroups()
	{
		if (DisplayColumns <= 1 || groupingMode == Grouping.None)
		{
			return;
		}
		numberOfListGroups = 0;
		string strA = null;
		string text = "";
		checked
		{
			foreach (DataRow row in Data.Rows)
			{
				text = row[GroupBy].ToString();
				if (string.Compare(strA, text, StringComparison.Ordinal) != 0)
				{
					strA = text;
					numberOfListGroups++;
				}
			}
		}
	}

	private void createAllFieldsForFilters()
	{
		allFieldsForFilters = new Hashtable();
		SPList sPList = SPContext.Current.List;
		Hashtable hashtable = new Hashtable(StringComparer.OrdinalIgnoreCase);
		if (sPList == null)
		{
			SPWeb web = SPContext.Current.Web;
			sPList = ((CachedListItemOfPage == null) ? web.Lists[ListItemOfPage.ParentList.ID] : web.Lists[CachedListItemOfPage.ParentList.ListID]);
		}
		if (sPList == null)
		{
			return;
		}
		foreach (SPField field in sPList.Fields)
		{
			if (!field.Hidden && field.Filterable && field.Type != SPFieldType.Computed)
			{
				addFieldIntoHashTable(hashtable, field);
			}
		}
		allFieldsForFilters.Add(string.Empty, hashtable);
	}

	private void createAllFieldsForDataViewMapping()
	{
		allFieldsForDataViewMapping = new Hashtable(StringComparer.OrdinalIgnoreCase);
		SPWeb web = SPContext.Current.Web;
		SPField field = web.AvailableFields[SPBuiltInFieldId.FileRef];
		addFieldIntoHashTable(allFieldsForDataViewMapping, field);
		if (CurrentQueryScope() == QueryScope.List)
		{
			if (TargetList == null)
			{
				return;
			}
			{
				foreach (SPField field4 in TargetList.Fields)
				{
					addFieldIntoHashTable(allFieldsForDataViewMapping, field4);
				}
				return;
			}
		}
		if (web == null)
		{
			return;
		}
		foreach (SPField availableField in web.AvailableFields)
		{
			addFieldIntoHashTable(allFieldsForDataViewMapping, availableField);
		}
	}

	private static void addFieldIntoHashTable(Hashtable table, SPField field)
	{
		string fieldTitle = GetFieldTitle(field);
		if (table.Contains(fieldTitle))
		{
			ArrayList arrayList = table[fieldTitle] as ArrayList;
			if (!arrayList.Contains(field))
			{
				arrayList.Add(field);
			}
		}
		else
		{
			ArrayList arrayList2 = new ArrayList();
			arrayList2.Add(field);
			table.Add(fieldTitle, arrayList2);
		}
	}

	private void createItemStyleList()
	{
		string serverRelativeItemXslLink = base.ServerRelativeItemXslLink;
		XmlDocument xslFile = CmsDataFormWebPart.GetXslFile(serverRelativeItemXslLink);
		XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(xslFile.NameTable);
		xmlNamespaceManager.AddNamespace("xsl", "http://www.w3.org/1999/XSL/Transform");
		XmlNodeList xmlNodeList = xslFile.DocumentElement.SelectNodes("/xsl:stylesheet/xsl:template", xmlNamespaceManager);
		int count = xmlNodeList.Count;
		itemStyleList = new ArrayList(count);
		hasHiddenStyle = false;
		for (int i = 0; i < count; i = checked(i + 1))
		{
			if (xmlNodeList[i].Attributes.GetNamedItem("name") != null)
			{
				string value = xmlNodeList[i].Attributes.GetNamedItem("name").Value;
				if (value == "HiddenSlots")
				{
					hasHiddenStyle = true;
				}
				else
				{
					itemStyleList.Add(value);
				}
			}
		}
		itemStyleList.Remove("HiddenSlots");
	}

	private void createAllSlotNames()
	{
		allSlotNames = new ArrayList();
		ArrayList arrayList = ItemStyleList;
		Hashtable hashtable = SlotNamesOfAllItemStyles;
		checked
		{
			for (int i = 0; i < arrayList.Count; i++)
			{
				string key = arrayList[i] as string;
				ArrayList arrayList2 = hashtable[key] as ArrayList;
				for (int j = 0; j < arrayList2.Count; j++)
				{
					string text = arrayList2[j] as string;
					if (!allSlotNames.Contains(text))
					{
						allSlotNames.Add(text);
					}
				}
			}
		}
	}

	private void createHiddenSlotNames()
	{
		hiddenSlotNames = new Hashtable();
		hiddenSlotNames.Add("__begincolumn", 0);
		hiddenSlotNames.Add("__begingroup", 0);
		hiddenSlotNames.Add("Style", 0);
		hiddenSlotNames.Add("GroupStyle", 0);
		hiddenSlotNames.Add("ID", 0);
		hiddenSlotNames.Add("WebId", 0);
		hiddenSlotNames.Add("ListId", 0);
		hiddenSlotNames.Add("DocumentIconImageUrl", 0);
	}

	private void addHiddenSlotNames(ArrayList slotNames)
	{
		for (int i = 0; i < slotNames.Count; i = checked(i + 1))
		{
			string key = slotNames[i] as string;
			if (!HiddenSlotNames.Contains(key))
			{
				HiddenSlotNames.Add(key, 0);
			}
		}
	}

	private void createSlotNamesOfAllItemStyles()
	{
		int count = ItemStyleList.Count;
		slotNamesOfAllItemStyles = new Hashtable(count);
		string columnName = "Style";
		DataTable dataTable = createTempDataTable();
		ContentByQueryWebPart contentByQueryWebPart = new ContentByQueryWebPart();
		contentByQueryWebPart.Data = dataTable;
		contentByQueryWebPart.HeaderXslLink = base.HeaderXslLink;
		contentByQueryWebPart.ItemXslLink = base.ItemXslLink;
		contentByQueryWebPart.MainXslLink = base.MainXslLink;
		contentByQueryWebPart.UseCopyUtil = false;
		if (HasHiddenStyle)
		{
			dataTable.Rows[0][columnName] = "HiddenSlots";
			contentByQueryWebPart.ForceDataBind(bDefer: false);
			StringDataTableXPathNavigator usedNavigator = contentByQueryWebPart.GetUsedNavigator();
			addHiddenSlotNames(usedNavigator.RequestedSlots);
		}
		for (int i = 0; i < count; i = checked(i + 1))
		{
			string text = ItemStyleList[i] as string;
			dataTable.Rows[0][columnName] = text;
			contentByQueryWebPart.ForceDataBind();
			StringDataTableXPathNavigator usedNavigator2 = contentByQueryWebPart.GetUsedNavigator();
			ArrayList value = removeHiddenSlots(usedNavigator2.RequestedSlots);
			slotNamesOfAllItemStyles.Add(text, value);
		}
	}

	private ArrayList removeHiddenSlots(ArrayList itemList)
	{
		ArrayList arrayList = new ArrayList();
		for (int i = 0; i < itemList.Count; i = checked(i + 1))
		{
			string text = itemList[i] as string;
			if (!HiddenSlotNames.Contains(text))
			{
				arrayList.Add(text);
			}
		}
		return arrayList;
	}

	private static DataTable createTempDataTable()
	{
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		dataTable.Columns.Add("Style", typeof(string));
		dataTable.Columns.Add("Title", typeof(string));
		dataTable.Columns.Add("Description", typeof(string));
		dataTable.Columns.Add("LinkUrl", typeof(string));
		dataTable.Columns.Add("ImageUrl", typeof(string));
		dataTable.Columns.Add("ImageUrlAltText", typeof(string));
		dataTable.Columns.Add("PubDate", typeof(string));
		dataTable.Columns.Add("FileExtension", typeof(string));
		dataTable.Columns.Add("FileSize", typeof(string));
		DataRow dataRow = dataTable.NewRow();
		dataRow["Title"] = string.Empty;
		dataRow["Description"] = string.Empty;
		dataRow["LinkUrl"] = string.Empty;
		dataRow["ImageUrl"] = string.Empty;
		dataRow["ImageUrlAltText"] = string.Empty;
		dataRow["PubDate"] = string.Empty;
		dataRow["FileExtension"] = string.Empty;
		dataRow["FileSize"] = string.Empty;
		dataTable.Rows.Add(dataRow);
		return dataTable;
	}

	private void createDefaultDataMapping()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("Title:{fa564e0f-0c70-4ab9-b863-0177e6ddd247},Title,Text;|");
		stringBuilder.Append("Description:{9da97a8a-1da5-4a77-98d3-4bc10456e700},_Comments,Note;|");
		stringBuilder.Append("LinkUrl:{94f89715-e097-4e8b-ba79-ea02aa8b7adb},FileRef,Lookup;|");
		stringBuilder.Append("ImageUrl:{B9E6F3AE-5632-4b13-B636-9D1A2BD67120},EncodedAbsThumbnailUrl,Computed;{543bc2cf-1f30-488e-8f25-6fe3b689d9ac},PublishingRollupImage,Image;|");
		dataMappings = stringBuilder.ToString();
	}

	internal static string getListGuid(SPWeb web, string listName)
	{
		SPList list = getList(web, listName);
		return list.ID.ToString();
	}

	private static SPList getList(SPWeb web, string listName)
	{
		try
		{
			return web.Lists[listName];
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(929459822u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ContentByQueryWebPart: The list name {0} is invalid. {1}", listName, ex.Message);
			throw new WebPartPageUserException(Resources.GetFormattedString("ListNameError"));
		}
	}

	private SPField getField(string fieldRef)
	{
		SPField sPField = null;
		if (CurrentQueryScope() == QueryScope.List)
		{
			sPField = getFieldFromCollection(Guid.Empty, fieldRef, TargetList.Fields);
			if (sPField == null)
			{
				Guid parsedGuid = Guid.Empty;
				if (StringUtility.TryParseGuid(fieldRef, out parsedGuid))
				{
					sPField = getFieldFromCollection(parsedGuid, null, TargetList.Fields);
				}
			}
		}
		else
		{
			Guid parsedGuid2 = Guid.Empty;
			if (StringUtility.TryParseGuid(fieldRef, out parsedGuid2))
			{
				sPField = getFieldFromCollection(parsedGuid2, null, SPContext.Current.Web.AvailableFields);
			}
			if (sPField == null)
			{
				sPField = getFieldFromCollection(Guid.Empty, fieldRef, SPContext.Current.Web.AvailableFields);
			}
		}
		return sPField;
	}

	internal static SPField getFieldFromCollection(Guid fieldId, string internalName, SPFieldCollection fields)
	{
		SPField sPField = null;
		try
		{
			if (fieldId.CompareTo(Guid.Empty) != 0)
			{
				sPField = fields[fieldId];
			}
		}
		catch (ArgumentException)
		{
		}
		try
		{
			if (sPField == null && !string.IsNullOrEmpty(internalName))
			{
				sPField = fields.GetFieldByInternalName(internalName);
			}
		}
		catch (ArgumentException)
		{
		}
		return sPField;
	}

	internal static SPWeb getWeb(string webUrl, out bool shouldDisposeWeb)
	{
		SPSite site = SPContext.Current.Site;
		SPWeb sPWeb = null;
		shouldDisposeWeb = false;
		if (SPContext.Current.Web.ServerRelativeUrl.Equals(webUrl, StringComparison.OrdinalIgnoreCase) || (string.IsNullOrEmpty(webUrl) && SPContext.Current.Web.IsRootWeb))
		{
			sPWeb = SPContext.Current.Web;
			ULS.SendTraceTag(1717922097u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ContentByQueryWebPart::GetWeb() uses context web instead");
		}
		else
		{
			sPWeb = site.OpenWeb(webUrl);
			shouldDisposeWeb = true;
			_ = sPWeb.IsRootWeb;
		}
		return sPWeb;
	}

	internal static void DisposeWeb(SPWeb web)
	{
		((IDisposable)web)?.Dispose();
	}

	internal SPContentTypeId getParentContentTypeId()
	{
		if (string.IsNullOrEmpty(contentTypeBeginsWithId))
		{
			return SPContentTypeId.Empty;
		}
		return new SPContentTypeId(contentTypeBeginsWithId);
	}

	private bool DataContainsColumn(string columnId, string columnName, out string validColumnReference)
	{
		bool result = false;
		validColumnReference = null;
		if (Data != null)
		{
			if (!string.IsNullOrEmpty(columnId) && Data.Columns.Contains(columnId))
			{
				result = true;
				validColumnReference = columnId;
			}
			else if (!string.IsNullOrEmpty(columnName) && Data.Columns.Contains(columnName))
			{
				result = true;
				validColumnReference = columnName;
			}
		}
		return result;
	}

	private static string ConvertColumnGuidToXmlLookupName(string columnName)
	{
		string text = XmlConvert.EncodeName(columnName);
		return text.Replace("-", "_x002D_");
	}

	private string GetQueryStringFilters()
	{
		StringBuilder sb = new StringBuilder();
		AppendQueryStringFilter(FilterField1, FilterValue1, ref sb);
		AppendQueryStringFilter(FilterField2, FilterValue2, ref sb);
		AppendQueryStringFilter(FilterField3, FilterValue3, ref sb);
		return sb.ToString();
	}

	private static void AppendQueryStringFilter(string filterField, string filterValue, ref StringBuilder sb)
	{
		if (!string.IsNullOrEmpty(filterField) && isQueryString(filterValue))
		{
			try
			{
				string itemName = string.Empty;
				string itemValueFromQueryString = getItemValueFromQueryString(filterValue, out itemName);
				sb.AppendFormat("&{0}={1}", itemName, itemValueFromQueryString);
			}
			catch (ContentByQueryWebPartException)
			{
			}
		}
	}

	private string GetCachedWssIds(string filterValue, string filterField, bool includeChildren, bool isContainsAll)
	{
		SiteCacheSettings siteCacheSettings = SiteCacheSettings.GetSiteCacheSettings(SPContext.Current.Site);
		bool cbqFlushOnTimeChange = siteCacheSettings.CbqFlushOnTimeChange;
		string key = filterValue + SPContext.Current.Site.ID.ToString() + (isContainsAll ? ContentByQueryWebPartConstants.containsAllKeyString : string.Empty) + (includeChildren ? ContentByQueryWebPartConstants.includeChildrenKeyString : string.Empty);
		if (cbqFlushOnTimeChange)
		{
			object obj = HttpContext.Current.Cache[key];
			if (obj != null)
			{
				return obj as string;
			}
		}
		string wSSIdFromTaxIds = ContentByQueryToolPart.getWSSIdFromTaxIds(filterValue, filterField, includeChildren, TargetFields, isContainsAll);
		if (cbqFlushOnTimeChange)
		{
			HttpContext.Current.Cache.Add(key, wSSIdFromTaxIds, null, DateTime.Now.AddSeconds(siteCacheSettings.CbqTimeToLive), Cache.NoSlidingExpiration, CacheItemPriority.Normal, null);
		}
		return wSSIdFromTaxIds;
	}

	internal static string GetFieldTitle(SPField field)
	{
		if (field.Id == ContentByQueryWebPartConstants.catchAllId)
		{
			return Resources.GetDocumentManagementString("KeyFiltersKeywordsCatchAll_AllTags");
		}
		return field.Title;
	}

	internal static string MakeServerRelUrl(string expression)
	{
		if (string.IsNullOrEmpty(expression))
		{
			return string.Empty;
		}
		if (!expression.EndsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			expression += "/";
		}
		return (string)SPUrlExpressionBuilder.EvaluateUrlExpression(expression);
	}

	internal static string MakeSiteRelExp(string expression)
	{
		if (string.IsNullOrEmpty(expression))
		{
			return string.Empty;
		}
		if (expression.StartsWith("~", StringComparison.OrdinalIgnoreCase))
		{
			return expression;
		}
		return SPUtility.SiteRelativeUrlPrefix.TrimEnd('/') + CommonUtilities.GetSiteRelativeUrlForWeb(expression);
	}

	private void DataViewMapFileRefColumn()
	{
		string validColumnReference = null;
		if (Data.Columns.Contains("LinkUrl") || !DataContainsColumn(ContentByQueryWebPartConstants.fileRefColumnId, ContentByQueryWebPartConstants.fileRefColumnName, out validColumnReference))
		{
			return;
		}
		Data.Columns.Add("LinkUrl", typeof(string));
		foreach (DataRow row in Data.Rows)
		{
			string fileRef = row[validColumnReference].ToString();
			fileRef = convertFileRefToUrl(fileRef);
			fileRef = SPContext.Current.Site.MakeFullUrl("/" + fileRef);
			row["LinkUrl"] = fileRef;
			ULS.SendTraceTag(1702114168u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ContentByQueryWebPart::AddContentQueryData() ResultItem FileRef: {0}", row[validColumnReference].ToString());
		}
	}

	private static void buildValueElementForUserId(StringBuilder sb, string userId)
	{
		sb.Append("<Values>");
		sb.Append("<Value Type=\"Integer\">");
		sb.Append(userId);
		sb.Append("</Value>");
		sb.Append("</Values>");
	}

	private static StringBuilder buildUserInQuery(string filterField, string userId)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<In>");
		buildFieldRefElementForTaxMultiField(stringBuilder, filterField);
		buildValueElementForUserId(stringBuilder, userId);
		stringBuilder.Append("</In>");
		return stringBuilder;
	}

	/// <summary>This function is called to update a <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ContentByQueryWebPart" /> object when it is pushed to another variation label.</summary>
	public void Update(PublishingWeb ownerWeb)
	{
		CommonUtilities.ConfirmNotNull(ownerWeb, "ownerWeb");
		if ((string.Compare(ServerTemplate, "850", StringComparison.OrdinalIgnoreCase) != 0 && string.Compare(serverTemplate, "101", StringComparison.OrdinalIgnoreCase) != 0) || string.IsNullOrEmpty(WebUrl))
		{
			return;
		}
		string sourceServerRelativeUrl = WebUrl;
		if (sourceServerRelativeUrl.StartsWith("~", StringComparison.OrdinalIgnoreCase))
		{
			sourceServerRelativeUrl = ownerWeb.GetSourceServerRelativeUrl(sourceServerRelativeUrl);
		}
		string variationUrlFromSourceUrl = ownerWeb.GetVariationUrlFromSourceUrl(sourceServerRelativeUrl);
		ListGuid = string.Empty;
		string text = ListName;
		if (!string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(sourceServerRelativeUrl) && !string.IsNullOrEmpty(WebUrl) && !sourceServerRelativeUrl.Equals(variationUrlFromSourceUrl))
		{
			SPSite rootSite = VariationContext.RootSite;
			SPWeb sPWeb = null;
			try
			{
				sPWeb = rootSite.OpenWeb(sourceServerRelativeUrl);
			}
			catch (ArgumentException)
			{
			}
			if (sPWeb != null && PublishingWeb.IsPublishingWeb(sPWeb))
			{
				PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(sPWeb);
				SPList sPList = publishingWeb.Web.Lists[text];
				if (MultiLingualResourceList.IsMultiLingualResource(sPList))
				{
					SPWeb sPWeb2 = null;
					try
					{
						sPWeb2 = rootSite.OpenWeb(variationUrlFromSourceUrl);
					}
					catch (ArgumentException)
					{
					}
					if (sPWeb2 != null && PublishingWeb.IsPublishingWeb(sPWeb2))
					{
						PublishingWeb publishingWeb2 = PublishingWeb.GetPublishingWeb(sPWeb2);
						MultiLingualResourceList multiLingualResourceList = new MultiLingualResourceList(sPList);
						SPList variation = multiLingualResourceList.GetVariation(publishingWeb2, publishingWeb2.Label);
						if (variation != null)
						{
							ListName = variation.Title;
						}
						publishingWeb2?.Close();
					}
					sPWeb2?.Close();
				}
				publishingWeb?.Close();
			}
			sPWeb?.Close();
		}
		WebUrl = ownerWeb.GetTargetSiteRelativeExpression(variationUrlFromSourceUrl);
	}

	private static void PrePopulateContentTypeNameFieldIdCache()
	{
		AddFieldNameToCache(SPBuiltInFieldId.Title, ContentByQueryWebPartConstants.titleColumnName);
		AddFieldNameToCache(SPBuiltInFieldId.ID, ContentByQueryWebPartConstants.idColumnName);
		AddFieldNameToCache(SPBuiltInFieldId.Author, ContentByQueryWebPartConstants.authorColumnName);
		AddFieldNameToCache(SPBuiltInFieldId.Editor, ContentByQueryWebPartConstants.editorColumnName);
		AddFieldNameToCache(SPBuiltInFieldId.Created, ContentByQueryWebPartConstants.createdColumnName);
		AddFieldNameToCache(SPBuiltInFieldId.FSObjType, ContentByQueryWebPartConstants.fsobjTypeColumnName);
		AddFieldNameToCache(SPBuiltInFieldId.FileRef, ContentByQueryWebPartConstants.fileRefColumnName);
		AddFieldNameToCache(SPBuiltInFieldId.PermMask, ContentByQueryWebPartConstants.permMaskColumnName);
		AddFieldNameToCache(SPBuiltInFieldId.ProgId, ContentByQueryWebPartConstants.progIdColumnName);
		AddFieldNameToCache(SPBuiltInFieldId.Modified, ContentByQueryWebPartConstants.modifiedColumnName);
		AddFieldNameToCache(SPBuiltInFieldId.PreviewOnForm, ContentByQueryWebPartConstants.previewColumnName);
		AddFieldNameToCache(SPBuiltInFieldId.File_x0020_Size, ContentByQueryWebPartConstants.fileSizeColumnName);
		AddFieldNameToCache(SPBuiltInFieldId.File_x0020_Type, ContentByQueryWebPartConstants.fileTypeColumnName);
		AddFieldNameToCache(FieldId.RollupImage, ContentByQueryWebPartConstants.rollupImageColumnName);
		AddFieldNameToCache(SPBuiltInFieldId._Level, ContentByQueryWebPartConstants.levelColumnName);
		AddFieldNameToCache(SPBuiltInFieldId.Description, ContentByQueryWebPartConstants.descriptionColumnName);
		AddFieldNameToCache(SPBuiltInFieldId._ModerationStatus, "_ModerationStatus");
		AddFieldNameToCache(SPBuiltInFieldId.CheckoutUser, "CheckoutUser");
		AddFieldNameToCache(SPBuiltInFieldId.Created_x0020_By, "Created_x0020_By");
		AddFieldNameToCache(SPBuiltInFieldId.Modified_x0020_By, "Modified_x0020_By");
		AddFieldNameToCache(SPBuiltInFieldId.FileLeafRef, "FileLeafRef");
		AddFieldNameToCache(SPBuiltInFieldId.Order, "Order");
		AddFieldNameToCache(SPBuiltInFieldId.Title, "Title");
		SPContentTypeCollection availableContentTypes = SPContext.Current.Web.AvailableContentTypes;
		AddOOBContentTypeIdToCacheFromCollection(ContentTypeId.ArticlePage, availableContentTypes);
		AddOOBContentTypeIdToCacheFromCollection(ContentTypeId.RedirectPage, availableContentTypes);
		AddOOBContentTypeIdToCacheFromCollection(ContentTypeId.WelcomePage, availableContentTypes);
		AddOOBContentTypeIdToCacheFromCollection(ContentTypeId.Page, availableContentTypes);
		AddOOBContentTypeIdToCacheFromCollection(ContentTypeId.PageLayout, availableContentTypes);
		AddOOBContentTypeIdToCacheFromCollection(ContentTypeId.MasterPage, availableContentTypes);
		AddOOBContentTypeIdToCacheFromCollection(WssContentTypeId.BasicPage, availableContentTypes);
		AddOOBContentTypeIdToCacheFromCollection(WssContentTypeId.Document, availableContentTypes);
		AddOOBContentTypeIdToCacheFromCollection(WssContentTypeId.MasterPage, availableContentTypes);
		AddOOBContentTypeIdToCacheFromCollection(WssContentTypeId.Picture, availableContentTypes);
		AddOOBContentTypeIdToCacheFromCollection(WssContentTypeId.WebPartPage, availableContentTypes);
		AddOOBContentTypeIdToCacheFromCollection(WssContentTypeId.Folder, availableContentTypes);
		AddOOBContentTypeIdToCacheFromCollection(WssContentTypeId.Discussion, availableContentTypes);
		AddOOBContentTypeIdToCacheFromCollection(WssContentTypeId.Announcement, availableContentTypes);
		AddOOBContentTypeIdToCacheFromCollection(WssContentTypeId.Event, availableContentTypes);
		AddOOBContentTypeIdToCacheFromCollection(WssContentTypeId.Item, availableContentTypes);
		AddOOBContentTypeIdToCacheFromCollection(WssContentTypeId.Issue, availableContentTypes);
		AddOOBContentTypeIdToCacheFromCollection(WssContentTypeId.Task, availableContentTypes);
	}

	private static void AddOOBContentTypeIdToCacheFromCollection(SPContentTypeId contentTypeId, SPContentTypeCollection cts)
	{
		SPContentType sPContentType = cts[contentTypeId];
		if (sPContentType != null)
		{
			AddContentTypeIdToCache(sPContentType.Name, Guid.Empty, Guid.Empty, sPContentType.Id.ToString());
		}
	}

	private static string GetContentTypeNameCacheKey(string contentTypeName, Guid siteId, Guid webId)
	{
		if (siteId == Guid.Empty || webId == Guid.Empty)
		{
			return contentTypeName;
		}
		return string.Format(CultureInfo.InvariantCulture, "{0}|{1}|{2}", new object[3]
		{
			siteId.ToString("N"),
			webId.ToString("N"),
			contentTypeName
		});
	}

	internal static bool TryGetContentTypeIdFromCache(string contentTypeName, Guid siteId, Guid webId, out string contentTypeId)
	{
		return ContentTypeNameFieldIdCache.TryGetValue(GetContentTypeNameCacheKey(contentTypeName, siteId, webId), out contentTypeId);
	}

	internal static void AddContentTypeIdToCache(string contentTypeName, Guid siteId, Guid webId, string contentTypeId)
	{
		if (siteId == Guid.Empty && webId != Guid.Empty)
		{
			ULS.SendTraceTag(1731224697u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ContentByQueryWebPart::AddContentTypeIdToCache() : NOT adding ct \"{0}\" from web \"{1}\" since site id is missing", contentTypeName, webId.ToString());
			return;
		}
		string contentTypeNameCacheKey = GetContentTypeNameCacheKey(contentTypeName, siteId, webId);
		if (!ContentTypeNameFieldIdCache.ContainsKey(contentTypeNameCacheKey) && ContentTypeNameFieldIdCache.Count < contentTypeNameFieldIdCacheLimit)
		{
			ContentTypeNameFieldIdCache[contentTypeNameCacheKey] = contentTypeId;
			ULS.SendTraceTag(1731224698u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "ContentByQueryWebPart::AddContentTypeIdToCache() : added ct \"{0}\" with key \"{1}\" and value \"{2}\"", contentTypeName, contentTypeNameCacheKey, contentTypeId);
		}
	}

	internal static bool TryGetFieldNameFromCache(Guid fieldId, out string fieldName)
	{
		if (fieldId != Guid.Empty)
		{
			return ContentTypeNameFieldIdCache.TryGetValue(fieldId.ToString("N"), out fieldName);
		}
		fieldName = null;
		return false;
	}

	internal static void AddFieldNameToCache(Guid fieldId, string fieldName)
	{
		if (fieldId != Guid.Empty)
		{
			string key = fieldId.ToString("N");
			if (!ContentTypeNameFieldIdCache.ContainsKey(key) && ContentTypeNameFieldIdCache.Count < contentTypeNameFieldIdCacheLimit)
			{
				ContentTypeNameFieldIdCache[key] = fieldName;
				ULS.SendTraceTag(1731224880u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "ContentByQueryWebPart::AddFieldNameToCache() : adding field ID \"{0}\" with name \"{1}\"", fieldId.ToString(), fieldName);
			}
		}
	}
}
