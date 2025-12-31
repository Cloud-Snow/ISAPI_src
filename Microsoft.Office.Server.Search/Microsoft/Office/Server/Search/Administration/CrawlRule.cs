using System;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Globalization;
using System.Security;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Internal.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a crawl rule.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CrawlRule
{
	private const string methodPost = "POST";

	private const string methodGet = "GET";

	private const int maxAuthDataLength = 5120;

	private const int maxPrivateAuthDataLength = 1024;

	private const int maxErrorPagesLength = 2048;

	private CrawlRuleCollection parent;

	private string path;

	private string oldPath;

	private string decodedPath;

	private int priority;

	private CrawlRuleType type;

	private CrawlRuleAuthenticationType authenticationType;

	private string accountName;

	private bool suppressIndexing;

	private bool followComplexUrls;

	private bool crawlAsHttp;

	private bool isAdvancedRegularExpression;

	private string contentClass;

	private bool hasBeenDeleted;

	private string authUrl;

	private string authData;

	private string miscData;

	private DateTime accountLastModified;

	private NameValueCollection authDataCollection;

	private StringCollection errorPagesCollection;

	private int pluggableSecurityTrimmerId = -1;

	internal string AuthUrl
	{
		set
		{
			authUrl = value;
		}
	}

	internal string AuthData
	{
		set
		{
			authData = value;
		}
	}

	internal string MiscData
	{
		set
		{
			miscData = value;
		}
	}

	internal string GathererPath
	{
		get
		{
			if (string.IsNullOrEmpty(oldPath))
			{
				return path;
			}
			return oldPath;
		}
	}

	/// <summary>Gets the parent <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRuleCollection" /> object for the crawl rule.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRuleCollection" /> object that represents the parent collection.</returns>
	public CrawlRuleCollection Parent
	{
		get
		{
			ThrowIfDeleted();
			return parent;
		}
	}

	/// <summary>Gets or sets the path that the crawl rule applies to.</summary>
	/// <returns>A string that contains the crawl rule path.</returns>
	public string Path
	{
		get
		{
			ThrowIfDeleted();
			return decodedPath;
		}
		set
		{
			ThrowIfDeleted();
			if (!VerifyPath(value))
			{
				ULS.SendTraceTag(1684813363u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Crawl rule path ('{0}') is not valid.", value);
				throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidCrawlRulePath), new object[1] { value }));
			}
			if (string.IsNullOrEmpty(oldPath))
			{
				oldPath = path;
			}
			path = value;
			decodedPath = DecodePath(path);
		}
	}

	/// <summary>Gets the priority setting for the crawl rule.</summary>
	/// <returns>A 32-bit integer that specifies the priority setting.</returns>
	public int Priority
	{
		get
		{
			ThrowIfDeleted();
			return priority;
		}
		set
		{
			ThrowIfDeleted();
			priority = value;
		}
	}

	/// <summary>Gets or sets the pluggable security trimmer ID for the crawl rule.</summary>
	/// <returns>A 32-bit integer that specifies the pluggable security trimmer ID.</returns>
	public int PluggableSecurityTrimmerId
	{
		get
		{
			return pluggableSecurityTrimmerId;
		}
		set
		{
			pluggableSecurityTrimmerId = value;
		}
	}

	/// <summary>Gets or sets the crawl rule type.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRuleType" />  enumeration specifying the type of crawl rule.</returns>
	public CrawlRuleType Type
	{
		get
		{
			ThrowIfDeleted();
			return type;
		}
		set
		{
			if (!Enum.IsDefined(typeof(CrawlRuleType), value))
			{
				throw new InvalidEnumArgumentException("Type", (int)value, typeof(CrawlRuleType));
			}
			ThrowIfDeleted();
			type = value;
		}
	}

	/// <summary>Gets the type of authentication used for the crawl rule.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRuleAuthenticationType" /> enumeration specifying the type of authentication.</returns>
	public CrawlRuleAuthenticationType AuthenticationType
	{
		get
		{
			ThrowIfDeleted();
			return authenticationType;
		}
	}

	/// <summary>Gets a string containing the account name for the crawl rule.</summary>
	/// <returns>A string containing the account name. </returns>
	public string AccountName
	{
		get
		{
			ThrowIfDeleted();
			if (type == CrawlRuleType.InclusionRule)
			{
				if (authenticationType == CrawlRuleAuthenticationType.DefaultRuleAccess)
				{
					return parent.Parent.DefaultGatheringAccount;
				}
				return accountName;
			}
			return string.Empty;
		}
	}

	public DateTime AccountLastModified
	{
		get
		{
			return accountLastModified;
		}
		internal set
		{
			accountLastModified = value;
		}
	}

	public string Method
	{
		get
		{
			ThrowIfDeleted();
			if (type == CrawlRuleType.InclusionRule && authenticationType == CrawlRuleAuthenticationType.FormRuleAccess)
			{
				if (authUrl == null)
				{
					ULS.SendTraceTag(1684813364u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "No auth url defined for rule ('{0}').", path);
					return string.Empty;
				}
				string[] array = authUrl.Split(';');
				if (array == null || array.Length == 0 || array[0] == null)
				{
					ULS.SendTraceTag(1684813365u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "No auth url defined for rule ('{0}').", path);
					return string.Empty;
				}
				if (array.Length == 1)
				{
					return "POST";
				}
				if (array[0].Equals("p", StringComparison.InvariantCultureIgnoreCase))
				{
					return "POST";
				}
				if (array[0].Equals("g", StringComparison.InvariantCultureIgnoreCase))
				{
					return "GET";
				}
				ULS.SendTraceTag(1684813366u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Invalid method defined for rule ('{0}').", path);
				return string.Empty;
			}
			return null;
		}
	}

	public string AuthenticationPath
	{
		get
		{
			ThrowIfDeleted();
			if (type == CrawlRuleType.InclusionRule && authenticationType == CrawlRuleAuthenticationType.FormRuleAccess)
			{
				if (authUrl == null)
				{
					ULS.SendTraceTag(1684813367u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "No auth url defined for rule ('{0}').", path);
					return string.Empty;
				}
				string[] array = authUrl.Split(';');
				if (array == null || array.Length == 0)
				{
					ULS.SendTraceTag(1684813368u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "No auth url defined for rule ('{0}').", path);
					return string.Empty;
				}
				if (array.Length == 1 && array[0] != null)
				{
					return array[0];
				}
				if (array.Length == 2 && array[1] != null)
				{
					return array[1];
				}
				ULS.SendTraceTag(1684813369u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Auth url of unexpected format for rule ('{0}').", path);
				return string.Empty;
			}
			return null;
		}
	}

	public NameValueCollection AuthenticationData
	{
		get
		{
			ThrowIfDeleted();
			if (type == CrawlRuleType.InclusionRule && authenticationType == CrawlRuleAuthenticationType.FormRuleAccess)
			{
				if (authDataCollection == null)
				{
					if (authData == null)
					{
						ULS.SendTraceTag(1684813409u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "No auth data defined for rule ('{0}').", path);
						return null;
					}
					NameValueCollection nameValueCollection = new NameValueCollection();
					string[] array = authData.Split('&');
					if (array != null)
					{
						string[] array2 = array;
						foreach (string text in array2)
						{
							if (text == null)
							{
								continue;
							}
							string[] array3 = text.Split('=');
							if (array3 == null || array3.Length == 0)
							{
								continue;
							}
							string text2 = array3[0].Trim();
							if (text2 != null && text2.Length != 0)
							{
								string value = string.Empty;
								if (array3.Length > 1 && array3[1] != null)
								{
									value = array3[1].Trim();
								}
								nameValueCollection.Add(text2, value);
							}
						}
					}
					authDataCollection = nameValueCollection;
				}
				NameValueCollection nameValueCollection2 = new NameValueCollection();
				nameValueCollection2.Add(authDataCollection);
				return nameValueCollection2;
			}
			ULS.SendTraceTag(1684813410u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Cannot check auth data for non-forms auth'd rule ('{0}') .", path);
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidAuthenticationType), new object[2]
			{
				path,
				authenticationType.ToString()
			}));
		}
	}

	public StringCollection ErrorPages
	{
		get
		{
			ThrowIfDeleted();
			if (type == CrawlRuleType.InclusionRule && (authenticationType == CrawlRuleAuthenticationType.FormRuleAccess || authenticationType == CrawlRuleAuthenticationType.CookieRuleAccess))
			{
				if (errorPagesCollection == null)
				{
					if (miscData == null)
					{
						ULS.SendTraceTag(1684813411u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "No error pages defined for rule ('{0}').", path);
						return null;
					}
					StringCollection stringCollection = new StringCollection();
					string[] array = miscData.Split(';');
					if (array != null)
					{
						string[] array2 = array;
						foreach (string text in array2)
						{
							if (text != null)
							{
								string text2 = text.Trim();
								if (text2.Length > 0)
								{
									stringCollection.Add(text2);
								}
							}
						}
					}
					errorPagesCollection = stringCollection;
				}
				StringCollection stringCollection2 = new StringCollection();
				StringEnumerator enumerator = errorPagesCollection.GetEnumerator();
				try
				{
					while (enumerator.MoveNext())
					{
						string current = enumerator.Current;
						stringCollection2.Add(current);
					}
					return stringCollection2;
				}
				finally
				{
					if (enumerator is IDisposable disposable)
					{
						disposable.Dispose();
					}
				}
			}
			return null;
		}
		set
		{
			ThrowIfDeleted();
			if (type == CrawlRuleType.InclusionRule && (authenticationType == CrawlRuleAuthenticationType.FormRuleAccess || authenticationType == CrawlRuleAuthenticationType.CookieRuleAccess))
			{
				if (value == null)
				{
					ULS.SendTraceTag(1684813412u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Cannot assign a null collection of error pages to the crawl rule.");
					throw new ArgumentNullException("value");
				}
				string text = _MakeErrorPageString(value);
				if (text.Length == 0)
				{
					throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EmptyMessage), "value");
				}
				miscData = text;
				errorPagesCollection = null;
				return;
			}
			ULS.SendTraceTag(1684813413u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Cannot set the error pages property anything but forms or cookie auth'd rules ('{0}') .", path);
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidAuthenticationType), new object[2]
			{
				path,
				authenticationType.ToString()
			}));
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the crawler should exclude the content of items that this rule applies to from the content index. </summary>
	/// <returns>true if the crawler should exclude the content; otherwise, false.</returns>
	public bool SuppressIndexing
	{
		get
		{
			ThrowIfDeleted();
			return suppressIndexing;
		}
		set
		{
			ThrowIfDeleted();
			suppressIndexing = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the index engine should crawl content with URLs that contain the question mark ("?") character.</summary>
	/// <returns>true if the index engine should crawl the content; otherwise, false.</returns>
	public bool FollowComplexUrls
	{
		get
		{
			ThrowIfDeleted();
			return followComplexUrls;
		}
		set
		{
			ThrowIfDeleted();
			followComplexUrls = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the crawler should crawl content from a hierarchical content source as HTTP content. </summary>
	/// <returns>true if the content is crawled over HTTP; otherwise, false.</returns>
	public bool CrawlAsHttp
	{
		get
		{
			ThrowIfDeleted();
			return crawlAsHttp;
		}
		set
		{
			ThrowIfDeleted();
			crawlAsHttp = value;
		}
	}

	public bool IsAdvancedRegularExpression
	{
		get
		{
			ThrowIfDeleted();
			return isAdvancedRegularExpression;
		}
		set
		{
			ThrowIfDeleted();
			isAdvancedRegularExpression = value;
		}
	}

	/// <summary>Gets or sets a string that is sent to the protocol handler for any content matching the crawl rule.</summary>
	/// <returns>A string containing the content class value.</returns>
	public string ContentClass
	{
		get
		{
			ThrowIfDeleted();
			return contentClass;
		}
		set
		{
			ThrowIfDeleted();
			contentClass = value;
		}
	}

	internal CrawlRule(CrawlRuleCollection parent, CrawlRuleType type, string path, int priority)
	{
		if (!Enum.IsDefined(typeof(CrawlRuleType), type))
		{
			throw new InvalidEnumArgumentException("type", (int)type, typeof(CrawlRuleType));
		}
		this.parent = parent;
		this.path = path;
		oldPath = string.Empty;
		decodedPath = DecodePath(this.path);
		this.priority = priority;
		this.type = type;
		authenticationType = CrawlRuleAuthenticationType.DefaultRuleAccess;
		accountName = string.Empty;
		suppressIndexing = false;
		followComplexUrls = false;
		crawlAsHttp = false;
		isAdvancedRegularExpression = false;
		contentClass = string.Empty;
		hasBeenDeleted = false;
		pluggableSecurityTrimmerId = -1;
	}

	private void ThrowIfDeleted()
	{
		if (hasBeenDeleted)
		{
			ULS.SendTraceTag(1684813362u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Crawl rule {0} already deleted.", path);
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectDeletedExceptionMessage), new object[1] { path }));
		}
	}

	internal void SetPriority(int pri)
	{
		priority = pri;
	}

	internal void SetAccountName(string account)
	{
		accountName = account;
	}

	internal void SetAuthenticationType(CrawlRuleAuthenticationType type)
	{
		if (!Enum.IsDefined(typeof(CrawlRuleAuthenticationType), type))
		{
			throw new InvalidEnumArgumentException("type", (int)type, typeof(CrawlRuleAuthenticationType));
		}
		authenticationType = type;
	}

	internal static bool VerifyPath(string str)
	{
		if (string.IsNullOrEmpty(str))
		{
			return false;
		}
		return true;
	}

	internal static string DecodePath(string path)
	{
		return path;
	}

	/// <summary>Deletes the crawl rule.</summary>
	public void Delete()
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(parent.Parent.SearchApplication, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		ThrowIfDeleted();
		parent.Remove(this);
		hasBeenDeleted = true;
	}

	/// <summary>Updates the <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRule" /> object with changes made to the crawl rule.</summary>
	public void Update()
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(parent.Parent.SearchApplication, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		ThrowIfDeleted();
		CrawlRuleInternal crawlRuleInternal = new CrawlRuleInternal();
		crawlRuleInternal.path = path;
		crawlRuleInternal.type = (int)type;
		crawlRuleInternal.suppressIndexing = suppressIndexing;
		crawlRuleInternal.followComplexUrls = followComplexUrls;
		crawlRuleInternal.crawlAsHttp = crawlAsHttp;
		crawlRuleInternal.isAdvancedRegularExpression = isAdvancedRegularExpression;
		crawlRuleInternal.contentClass = contentClass;
		crawlRuleInternal.pluggableSecurityTrimmerId = PluggableSecurityTrimmerId;
		crawlRuleInternal.miscData = miscData;
		string text = ((!string.IsNullOrEmpty(oldPath)) ? oldPath : path);
		path = parent.Parent.SearchApplication.SearchApi.UpdateCrawlRule(text, crawlRuleInternal);
		decodedPath = DecodePath(path);
		oldPath = string.Empty;
	}

	/// <summary>Tests a specified URL to determine if the URL triggered a crawl rule.</summary>
	/// <returns>true if the specified URL triggered the crawl rule; otherwise, false.</returns>
	/// <param name="url">A string that specifies the URL to test.</param>
	public bool Test(string url)
	{
		ThrowIfDeleted();
		return parent.Parent.SearchApplication.SearchApi.TestCrawlRule(path, url);
	}

	/// <summary>Sets the authentication type, user name, and password information for the index engine to use when crawling content that the crawl rule applies to.</summary>
	/// <param name="type">A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRuleAuthenticationType" /> enumeration specifying the authentication type.</param>
	/// <param name="accountName">A string that specifies the account name.</param>
	/// <param name="accountPassword">A string that specifies the account password.</param>
	public void SetCredentials(CrawlRuleAuthenticationType type, string accountName, SecureString accountPassword)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(parent.Parent.SearchApplication, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		if (!Enum.IsDefined(typeof(CrawlRuleAuthenticationType), type))
		{
			throw new InvalidEnumArgumentException("type", (int)type, typeof(CrawlRuleAuthenticationType));
		}
		ThrowIfDeleted();
		DateTime utcNow = DateTime.UtcNow;
		try
		{
			switch (type)
			{
			case CrawlRuleAuthenticationType.DefaultRuleAccess:
			case CrawlRuleAuthenticationType.AnonymousAccess:
				parent.Parent.SearchApplication.SearchApi.SetCrawlRuleCredentials2(path, (int)type, string.Empty, string.Empty, string.Empty, string.Empty, utcNow);
				break;
			case CrawlRuleAuthenticationType.NTLMAccountRuleAccess:
			case CrawlRuleAuthenticationType.BasicAccountRuleAccess:
				parent.Parent.SearchApplication.SearchApi.SetCrawlRuleCredentials2(path, (int)type, accountName, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SecureStringToString(accountPassword), string.Empty, string.Empty, utcNow);
				break;
			case CrawlRuleAuthenticationType.CertificateRuleAccess:
				parent.Parent.SearchApplication.SearchApi.SetCrawlRuleCredentials2(path, (int)type, accountName, string.Empty, string.Empty, string.Empty, utcNow);
				break;
			default:
				ULS.SendTraceTag(1684813414u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Cannot set the crawl rule ('{0}') to an invalid authentication type ({1}).", path, type);
				throw new InvalidEnumArgumentException("type", (int)type, typeof(CrawlRuleAuthenticationType));
			}
		}
		catch
		{
			ULS.SendTraceTag(1684813415u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to set the credentials for the crawl rule ('{0}').", path);
			throw;
		}
		accountLastModified = utcNow;
		this.accountName = accountName;
		authenticationType = type;
	}

	public void SetCredentials(CrawlRuleAuthenticationType type, string authSubmissionMethod, string authSubmissionPath, NameValueCollection authData, NameValueCollection privateAuthData, StringCollection errorPages)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(parent.Parent.SearchApplication, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		ThrowIfDeleted();
		if (type != CrawlRuleAuthenticationType.FormRuleAccess)
		{
			throw new InvalidEnumArgumentException("type", (int)type, typeof(CrawlRuleAuthenticationType));
		}
		if (authSubmissionMethod == null)
		{
			throw new ArgumentNullException("authSubmissionMethod", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NullMessage));
		}
		if (authSubmissionPath == null)
		{
			throw new ArgumentNullException("authSubmissionPath", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NullMessage));
		}
		StringBuilder stringBuilder = new StringBuilder();
		if (authSubmissionMethod.Equals("post", StringComparison.InvariantCultureIgnoreCase))
		{
			stringBuilder.Append("p;");
		}
		else
		{
			if (!authSubmissionMethod.Equals("get", StringComparison.InvariantCultureIgnoreCase))
			{
				throw new ArgumentOutOfRangeException("authSubmissionMethod", authSubmissionMethod, string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidArgumentsgErrorText), new object[1] { "authSubmissionMethod" }));
			}
			stringBuilder.Append("g;");
		}
		authSubmissionPath = authSubmissionPath.Trim();
		if (authSubmissionPath.Length == 0)
		{
			throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EmptyMessage), "authSubmissionPath");
		}
		stringBuilder.Append(authSubmissionPath);
		string authString = _MakeAuthDataString(authData, 5120);
		string authString2 = _MakeAuthDataString(privateAuthData, 1024);
		string text = _MakeErrorPageString(errorPages);
		if (text.Length == 0)
		{
			throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EmptyMessage), "errorPages");
		}
		DateTime utcNow = DateTime.UtcNow;
		try
		{
			parent.Parent.SearchApplication.SearchApi.SetCrawlRuleCredentials2(path, (int)type, stringBuilder.ToString(), authString, authString2, text, utcNow);
		}
		catch
		{
			ULS.SendTraceTag(1684813416u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to set the forms auth credentials for the crawl rule ('{0}').", path);
			throw;
		}
		accountLastModified = utcNow;
		authenticationType = type;
		authUrl = stringBuilder.ToString();
		this.authData = authString;
		miscData = text;
		authDataCollection = null;
		errorPagesCollection = null;
	}

	public void SetCredentials(CrawlRuleAuthenticationType type, StringCollection cookies, StringCollection errorPages)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(parent.Parent.SearchApplication, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		ThrowIfDeleted();
		if (type != CrawlRuleAuthenticationType.CookieRuleAccess)
		{
			throw new InvalidEnumArgumentException("type", (int)type, typeof(CrawlRuleAuthenticationType));
		}
		StringBuilder stringBuilder = new StringBuilder();
		if (cookies != null)
		{
			StringEnumerator enumerator = cookies.GetEnumerator();
			try
			{
				while (enumerator.MoveNext())
				{
					string current = enumerator.Current;
					if (current == null)
					{
						continue;
					}
					string text = current.Trim();
					if (text.Length > 0)
					{
						if (stringBuilder.Length + text.Length + "; ".Length >= 1024)
						{
							throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TooLongMessage), new object[1] { 1024 }), "cookies");
						}
						stringBuilder.Append(text);
						stringBuilder.Append("; ");
					}
				}
			}
			finally
			{
				if (enumerator is IDisposable disposable)
				{
					disposable.Dispose();
				}
			}
		}
		if (stringBuilder.Length == 0)
		{
			throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EmptyMessage), "cookies");
		}
		string text2 = _MakeErrorPageString(errorPages);
		if (text2.Length == 0)
		{
			throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EmptyMessage), "errorPages");
		}
		DateTime utcNow = DateTime.UtcNow;
		try
		{
			parent.Parent.SearchApplication.SearchApi.SetCrawlRuleCredentials2(path, (int)type, stringBuilder.ToString(), text2, string.Empty, string.Empty, utcNow);
		}
		catch
		{
			ULS.SendTraceTag(1684813417u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to set the cookies auth credentials for the crawl rule ('{0}').", path);
			throw;
		}
		accountLastModified = utcNow;
		authenticationType = type;
		miscData = text2;
		errorPagesCollection = null;
	}

	private string _MakeAuthDataString(NameValueCollection authDataCollection, int maxLength)
	{
		if (authDataCollection == null || authDataCollection.Count == 0)
		{
			return string.Empty;
		}
		char[] anyOf = new char[2] { '=', '&' };
		StringBuilder stringBuilder = new StringBuilder();
		for (int i = 0; i < authDataCollection.Count; i++)
		{
			string text = authDataCollection.GetKey(i);
			if (text != null)
			{
				text = text.Trim();
			}
			if (string.IsNullOrEmpty(text) || text.IndexOfAny(anyOf) >= 0)
			{
				throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidValueErrorText), new object[1] { text }), "authDataCollection");
			}
			string text2 = authDataCollection.Get(i);
			text2 = ((text2 != null) ? text2.Trim() : string.Empty);
			if (text2.IndexOfAny(anyOf) >= 0)
			{
				throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidValueErrorText), new object[1] { text2 }), "authDataCollection");
			}
			if (stringBuilder.Length + text.Length + text2.Length + 1 + 1 >= maxLength)
			{
				throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TooLongMessage), new object[1] { maxLength }), "authDataCollection");
			}
			stringBuilder.Append(text);
			stringBuilder.Append('=');
			stringBuilder.Append(text2);
			stringBuilder.Append('&');
		}
		return stringBuilder.ToString();
	}

	private string _MakeErrorPageString(StringCollection errorPagesCollection)
	{
		if (errorPagesCollection == null || errorPagesCollection.Count == 0)
		{
			return string.Empty;
		}
		char[] anyOf = new char[1] { ';' };
		StringBuilder stringBuilder = new StringBuilder();
		StringEnumerator enumerator = errorPagesCollection.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				if (current == null)
				{
					continue;
				}
				string text = current.Trim();
				if (text.Length > 0)
				{
					if (stringBuilder.Length + text.Length + 1 >= 2048)
					{
						throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TooLongMessage), new object[1] { 2048 }), "errorPagesCollection");
					}
					if (current.IndexOfAny(anyOf) >= 0)
					{
						throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidValueErrorText), new object[1] { text }), "authDataCollection");
					}
					stringBuilder.Append(text);
					stringBuilder.Append(';');
				}
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
		return stringBuilder.ToString();
	}
}
