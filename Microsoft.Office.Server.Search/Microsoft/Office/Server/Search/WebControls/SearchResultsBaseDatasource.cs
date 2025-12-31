using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Net;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.WebControls;

/// <summary>Provides the base class for the data source control used to retrieve the federated search results for the federated results Web Parts. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SearchResultsBaseDatasource : DataSourceControl
{
	private const string ASPNetEventTargetTagID = "__EVENTTARGET";

	private const string PoeplePopupControlID = "PopupControl51A944753DF0430C8FE1EBAA70F3E945";

	private SearchResultsBaseDatasourceView _View;

	private int _ResultsPerPage = 10;

	private string _Query;

	private string _SupplementalQuery;

	private bool _RemoveDuplicates = true;

	private bool _EnableStemming;

	private bool _EnablePhonetic;

	private bool _EnableNicknames;

	private bool _IgnoreNoise = true;

	private string _PropertiesToRetrieve;

	private bool _UseLocationVisualisation = true;

	private SearchResultsBaseWebPart _ParentWebpart;

	private SortCollection _SortOrder;

	private CultureInfo _QueryLanguage;

	private int _StartAt = 1;

	private Dictionary<string, ICredentials> _UserCredentials = new Dictionary<string, ICredentials>();

	private bool _isInPopupControlAsyncPostBackInitialized;

	private SPDateFormat _DateFormat = SPDateFormat.DateOnly;

	private bool _isInPopupControlAsyncPostBack;

	private string _RankingModelID = string.Empty;

	private bool _IsLocationPeople;

	public bool IsInPopupControlAsyncPostBack
	{
		get
		{
			if (!_isInPopupControlAsyncPostBackInitialized)
			{
				if (ParentWebpart == null)
				{
					ULS.SendTraceTag(1684944179u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "Parent webpart is null.");
					_isInPopupControlAsyncPostBack = false;
					_isInPopupControlAsyncPostBackInitialized = true;
					return _isInPopupControlAsyncPostBack;
				}
				Page page = ParentWebpart.Page;
				if (page == null)
				{
					ULS.SendTraceTag(1684944180u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "control.Page is null.");
					_isInPopupControlAsyncPostBack = false;
					_isInPopupControlAsyncPostBackInitialized = true;
					return _isInPopupControlAsyncPostBack;
				}
				ScriptManager current = ScriptManager.GetCurrent(page);
				if (current == null)
				{
					ULS.SendTraceTag(1684944181u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "page.ScriptManager is null.");
					_isInPopupControlAsyncPostBack = false;
					_isInPopupControlAsyncPostBackInitialized = true;
					return _isInPopupControlAsyncPostBack;
				}
				if (current.IsInAsyncPostBack)
				{
					string text = current.AsyncPostBackSourceElementID;
					if (string.IsNullOrEmpty(text))
					{
						HttpRequest request = page.Request;
						if (request == null)
						{
							ULS.SendTraceTag(1684944182u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "page.Request is null.");
							_isInPopupControlAsyncPostBack = false;
							_isInPopupControlAsyncPostBackInitialized = true;
							return _isInPopupControlAsyncPostBack;
						}
						NameValueCollection form = request.Form;
						if (form == null)
						{
							ULS.SendTraceTag(1684944183u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "page.Request.Form is null.");
							_isInPopupControlAsyncPostBack = false;
							_isInPopupControlAsyncPostBackInitialized = true;
							return _isInPopupControlAsyncPostBack;
						}
						text = form["__EVENTTARGET"];
					}
					if (string.IsNullOrEmpty(text))
					{
						ULS.SendTraceTag(1684944184u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "Could not fetch asyncPostBackSourceElementID.");
						_isInPopupControlAsyncPostBack = false;
						_isInPopupControlAsyncPostBackInitialized = true;
						return _isInPopupControlAsyncPostBack;
					}
					if (text.IndexOf("PopupControl51A944753DF0430C8FE1EBAA70F3E945", StringComparison.Ordinal) != -1)
					{
						ULS.SendTraceTag(1684944185u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "Special control id {0} found.", text);
						_isInPopupControlAsyncPostBack = true;
						_isInPopupControlAsyncPostBackInitialized = true;
						return _isInPopupControlAsyncPostBack;
					}
					ULS.SendTraceTag(1684944225u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Control id {0} does not match special id.", text);
					_isInPopupControlAsyncPostBack = false;
					_isInPopupControlAsyncPostBackInitialized = true;
					return _isInPopupControlAsyncPostBack;
				}
				ULS.SendTraceTag(1684944226u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "not in async post back.");
				_isInPopupControlAsyncPostBack = false;
				_isInPopupControlAsyncPostBackInitialized = true;
				return _isInPopupControlAsyncPostBack;
			}
			return _isInPopupControlAsyncPostBack;
		}
	}

	/// <summary>Gets or sets the text for the search query.</summary>
	/// <returns>The string containing the query text.</returns>
	public string Query
	{
		get
		{
			return _Query;
		}
		set
		{
			_Query = value;
		}
	}

	/// <summary>Gets or sets additional query terms for the search query to the federated location.</summary>
	/// <returns>The string containing the query text.</returns>
	public string SupplementalQuery
	{
		get
		{
			return _SupplementalQuery;
		}
		set
		{
			_SupplementalQuery = value;
		}
	}

	/// <summary>Gets or sets the number of rows to return for each search results page. </summary>
	/// <returns>The number of rows that are returned for each search results page.</returns>
	public int ResultsPerPage
	{
		get
		{
			return _ResultsPerPage;
		}
		set
		{
			_ResultsPerPage = value;
			if (value < 0)
			{
				_ResultsPerPage = 0;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to remove duplicate items from the federated search results.</summary>
	/// <returns>true if duplicate items are removed from the search results; otherwise, false.</returns>
	public bool RemoveDuplicates
	{
		get
		{
			return _RemoveDuplicates;
		}
		set
		{
			_RemoveDuplicates = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether stemming is enabled.</summary>
	/// <returns>true if the stemming is enabled; otherwise, false.
	/// </returns>
	public bool EnableStemming
	{
		get
		{
			return _EnableStemming;
		}
		set
		{
			_EnableStemming = value;
		}
	}

	public bool EnablePhonetic
	{
		get
		{
			return _EnablePhonetic;
		}
		set
		{
			_EnablePhonetic = value;
		}
	}

	public bool EnableNicknames
	{
		get
		{
			return _EnableNicknames;
		}
		set
		{
			_EnableNicknames = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether noise words are included in the search query passed to the federated location. </summary>
	/// <returns>true if noise words are not included in the search query; otherwise, false if they are included in the search query.</returns>
	public bool IgnoreNoise
	{
		get
		{
			return _IgnoreNoise;
		}
		set
		{
			_IgnoreNoise = value;
		}
	}

	/// <summary>Specifies the list of properties retrieved from the federated search location.</summary>
	/// <returns>The string containing the XML specifying the properties that are returned for the federated search location.</returns>
	public string PropertiesToRetrieve
	{
		get
		{
			return _PropertiesToRetrieve;
		}
		set
		{
			_PropertiesToRetrieve = value;
		}
	}

	/// <summary>Gets or sets a Boolean value indicating whether the Federated Results Web Part uses the XSLT transformation specified in the federated location's definition.</summary>
	/// <returns>true if the Federated Results Web Part uses the XSLT specified in the location definition; otherwise, false if the XSLT is specified in the Web Part's Xsl property.</returns>
	public bool UseLocationVisualization
	{
		get
		{
			return _UseLocationVisualisation;
		}
		set
		{
			_UseLocationVisualisation = value;
		}
	}

	/// <summary>Gets or sets the locale for the query.</summary>
	/// <returns>The locale ID.</returns>
	public CultureInfo QueryLanguage
	{
		get
		{
			return _QueryLanguage;
		}
		set
		{
			_QueryLanguage = value;
		}
	}

	/// <summary>Gets or sets the first row that is included in the federated search results.</summary>
	/// <returns>The row index. The default value is 1.</returns>
	public int StartAt
	{
		get
		{
			return _StartAt;
		}
		set
		{
			_StartAt = value;
		}
	}

	/// <summary>Defines how the federated search results are sorted.</summary>
	/// <returns>A collection of <see cref="T:Microsoft.Office.Server.Search.Query.Sort" /> structures defining how the federated search results are sorted. </returns>
	public SortCollection SortOrder
	{
		get
		{
			if (_SortOrder == null)
			{
				_SortOrder = new SortCollection();
			}
			return _SortOrder;
		}
	}

	public string RankingModelID
	{
		get
		{
			return _RankingModelID;
		}
		set
		{
			_RankingModelID = value;
		}
	}

	internal bool IsLocationPeople
	{
		get
		{
			return _IsLocationPeople;
		}
		set
		{
			_IsLocationPeople = value;
		}
	}

	/// <summary>Gets or sets the parent <see cref="T:Microsoft.Office.Server.Search.WebControls.SearchResultsBaseWebPart" /> Web Part for the <see cref="T:Microsoft.Office.Server.Search.WebControls.SearchResultsBaseDataSource" /> object.</summary>
	/// <returns>An instance of a <see cref="T:Microsoft.Office.Server.Search.WebControls.SearchResultsBaseWebPart" /> Web Part.</returns>
	public virtual SearchResultsBaseWebPart ParentWebpart
	{
		get
		{
			return _ParentWebpart;
		}
		set
		{
			_ParentWebpart = value;
		}
	}

	/// <summary>Gets a Boolean value that specifies whether the federated location configured for the Federated Results Web Part is ready to serve the search query. </summary>
	/// <returns>true if the federated location is ready to serve the query; otherwise, false.</returns>
	public virtual bool IsTriggered
	{
		get
		{
			if (View == null)
			{
				ULS.SendTraceTag(1684944227u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "No view is assoicated with the datasource");
				return false;
			}
			return View.IsTriggered;
		}
	}

	/// <summary>Represents the user credentials to pass with the search query to the federated location.</summary>
	/// <returns>The user credentials to pass.
	/// </returns>
	public Dictionary<string, ICredentials> UserCredentials => _UserCredentials;

	public SPDateFormat DateFormat
	{
		get
		{
			return _DateFormat;
		}
		set
		{
			_DateFormat = value;
		}
	}

	/// <summary>Gets or sets the data source view.</summary>
	/// <returns>The data source view. </returns>
	protected SearchResultsBaseDatasourceView View
	{
		get
		{
			return _View;
		}
		set
		{
			_View = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.WebControls.SearchResultsBaseDatasource" /> class.</summary>
	/// <param name="ParentWebpart"></param>
	public SearchResultsBaseDatasource(SearchResultsBaseWebPart ParentWebpart)
	{
		_ParentWebpart = ParentWebpart;
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.Search.WebControls.SearchResultsBaseDatasourceView" /> object associated with the SearchResultsBaseDatasource control.</summary>
	public virtual SearchResultsBaseDatasourceView GetView()
	{
		return View;
	}

	/// <summary>Indicates that all properties have been set on the data source.</summary>
	public void AllPropertiesSet()
	{
		if (View == null)
		{
			throw new InvalidOperationException();
		}
		View.SetPropertiesOnQdra();
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.Search.WebControls.SearchResultsBaseDatasourceView" /> object associated with the SearchResultsBaseDatasource control.</summary>
	/// <param name="viewName"></param>
	protected override DataSourceView GetView(string viewName)
	{
		return GetView();
	}
}
