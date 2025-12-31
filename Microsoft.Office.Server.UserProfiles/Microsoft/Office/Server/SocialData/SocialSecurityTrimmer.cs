using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.SocialData;

internal sealed class SocialSecurityTrimmer : ISocialSecurityTrimmer
{
	internal class UrlsZoneConvertor
	{
		private SPSite site;

		private Dictionary<string, List<SPUrlZone>> hosts;

		private Dictionary<string, string> urlConversion;

		public Dictionary<string, string> ConvertedUrlMap => urlConversion;

		public UrlsZoneConvertor()
		{
			urlConversion = new Dictionary<string, string>();
		}

		public UrlsZoneConvertor(SPSite site, Dictionary<string, List<SPUrlZone>> hosts)
		{
			this.site = site;
			this.hosts = hosts;
			urlConversion = new Dictionary<string, string>();
		}

		private string ConvertUrlToCurrentZone(string urlToConvert)
		{
			urlToConvert = urlToConvert.ToUpper(CultureInfo.InvariantCulture);
			string text = urlToConvert;
			Uri uri = new Uri(urlToConvert);
			checked
			{
				string text2 = urlToConvert.Substring(0, urlToConvert.Length - uri.LocalPath.Length);
				string text3 = site.Url.ToUpper(CultureInfo.InvariantCulture);
				Uri uri2 = new Uri(text3);
				string text4 = text3.Substring(0, text3.Length - uri2.LocalPath.Length);
				if (!text2.Equals(text4))
				{
					ULS.SendTraceTag(5787979u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "ConvertUrlToCurrentZone: Host mismatch so need to convert from : {0} to {1} for URL : {2}", text2, text4, urlToConvert);
					if (hosts.ContainsKey(uri.Host))
					{
						if (string.IsNullOrEmpty(text4))
						{
							throw new ArgumentException("site url is null or empty");
						}
						ULS.SendTraceTag(5787980u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "ConvertUrlToCurrentZone: Replacing {0} by {1} in URL : {2}", text2, text4, urlToConvert);
						text = urlToConvert.Replace(text2, text4);
						ULS.SendTraceTag(5787981u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "ConvertUrlToCurrentZone: Before URL : {0}  After URL : {1}", urlToConvert, text);
					}
					else
					{
						ULS.SendTraceTag(5787982u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "Host {0} not found in the URL lookup for web app : {1}", uri.Host, site.WebApplication.Name);
					}
				}
				else
				{
					ULS.SendTraceTag(5787983u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "ConvertUrlToCurrentZone: Conversion not needed for URL : {0}", urlToConvert);
				}
				return text;
			}
		}

		public void ConvertAllUrlsToCurrentZone(IEnumerator<string> urls)
		{
			SPUrlZone value = SPUrlZone.Default;
			bool flag = VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.WexUserProfileO15PortBugFix);
			if (flag)
			{
				value = SPAlternateUrl.Lookup(SPAlternateUrl.ContextUri).UrlZone;
			}
			urls.MoveNext();
			while (urls.Current != null)
			{
				string current = urls.Current;
				if (flag)
				{
					Uri uri = SPFarm.Local.AlternateUrlCollections.RebaseUriWithAlternateUri(new Uri(current), value);
					urlConversion[current] = uri.ToString().ToUpper(CultureInfo.InvariantCulture);
				}
				else
				{
					urlConversion[current] = ConvertUrlToCurrentZone(current);
				}
				urls.MoveNext();
			}
		}
	}

	private const string PathKeyWord = "path";

	private const string OriginalPathKeyWord = "OriginalPath";

	private const string MySiteSecurityTrimmer = "MySiteSecurityTrimmer";

	private SearchServiceApplicationProxy m_queryService;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private List<Regex> m_ExcludePaths = new List<Regex>();

	internal static Dictionary<Guid, Dictionary<string, List<SPUrlZone>>> alternateHosts = new Dictionary<Guid, Dictionary<string, List<SPUrlZone>>>();

	internal static object alternateHostsMapLock = new object();

	public SocialSecurityTrimmer()
		: this(SPServiceContext.Current)
	{
	}

	internal SocialSecurityTrimmer(SPServiceContext spServiceContext)
	{
		if (null == spServiceContext)
		{
			throw new ArgumentNullException("spServiceContext");
		}
		m_UserProfileApplicationProxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(spServiceContext);
		try
		{
			string mySitePortalUrl = m_UserProfileApplicationProxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, spServiceContext);
			string mySitePortalLayoutsUrl = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetMySitePortalLayoutsUrl(spServiceContext, "");
			if (!string.IsNullOrEmpty(mySitePortalUrl))
			{
				List<string> list = new List<string>
				{
					"default.aspx", "person.aspx", "threadview.aspx", "tagprofile.aspx", "personcontent.aspx", "discussion.aspx", "mypeople.aspx", "OrganizationView.aspx", "blog.xsl", "mysite.master",
					"mysite15.master"
				};
				string text = string.Join("|", list.ToArray());
				Uri uri = new Uri(UrlUtility.EnsureTrailingSlash(mySitePortalUrl));
				m_ExcludePaths.Add(new Regex("^" + uri.AbsoluteUri + "(" + text + ")", RegexOptions.IgnoreCase | RegexOptions.Singleline));
			}
			if (!string.IsNullOrEmpty(mySitePortalLayoutsUrl))
			{
				Uri uri2 = new Uri(UrlUtility.EnsureTrailingSlash(mySitePortalLayoutsUrl));
				m_ExcludePaths.Add(new Regex("^" + uri2.AbsoluteUri, RegexOptions.IgnoreCase | RegexOptions.Singleline));
			}
			if (SPContext.Current == null || SPContext.Current.Web == null)
			{
				m_queryService = (SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(spServiceContext);
				ULS.SendTraceTag(2380110u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.High, "No Current Context. Falling back SearchServiceApplicationProxy");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1668114227u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.High, "Failed to get SearchServiceApplicationProxy: {0}", ex.ToString());
		}
	}

	public List<Uri> Trim(List<Uri> target)
	{
		return SecurityTrim(target);
	}

	public void Initialize(NameValueCollection nv)
	{
	}

	private List<Uri> SecurityTrim(List<Uri> urls)
	{
		List<Uri> list = new List<Uri>();
		if ((SPContext.Current == null || SPContext.Current.Web == null) && m_queryService == null)
		{
			ULS.SendTraceTag(2380111u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.High, "Missing Expected SPContext and fallback QueryService");
			return list;
		}
		List<Uri> list2 = new List<Uri>();
		if (urls.Count != 0)
		{
			Dictionary<string, List<Uri>> dictionary = new Dictionary<string, List<Uri>>();
			foreach (Uri url in urls)
			{
				if (url == null)
				{
					continue;
				}
				if (MustBeExcluded(url, m_ExcludePaths))
				{
					list2.Add(url);
					continue;
				}
				string key = AdjustURLToPath(url.AbsoluteUri);
				if (!dictionary.ContainsKey(key))
				{
					dictionary[key] = new List<Uri>();
				}
				dictionary[key].Add(url);
			}
			list = ExecuteSecurityTrimming(dictionary);
			if (list2.Count != 0)
			{
				list.AddRange(list2);
			}
		}
		return list;
	}

	private static bool MustBeExcluded(Uri uri, List<Regex> patterns)
	{
		foreach (Regex pattern in patterns)
		{
			if (pattern.IsMatch(uri.AbsoluteUri))
			{
				return true;
			}
		}
		return false;
	}

	internal static Dictionary<string, List<SPUrlZone>> GetAlternateHosts(SPWebApplication webApplication)
	{
		if (!alternateHosts.ContainsKey(webApplication.Id))
		{
			SPAlternateUrlCollection alternateUrls = webApplication.AlternateUrls;
			ULS.SendTraceTag(5787975u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "Quering for the AAMs for the web application id {0}", webApplication.Id);
			lock (alternateHostsMapLock)
			{
				ULS.SendTraceTag(5787976u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "Acquired alternateHostsMapLock");
				if (!alternateHosts.ContainsKey(webApplication.Id))
				{
					Dictionary<string, List<SPUrlZone>> dictionary = new Dictionary<string, List<SPUrlZone>>();
					foreach (SPAlternateUrl item in alternateUrls)
					{
						if (!dictionary.ContainsKey(item.Uri.Host))
						{
							dictionary[item.Uri.Host] = new List<SPUrlZone>();
						}
						dictionary[item.Uri.Host].Add(item.UrlZone);
						ULS.SendTraceTag(5787977u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "Adding the host {0} in zone {1} for web application id {2}", item.Uri.Host, item.UrlZone, webApplication.Id);
					}
					alternateHosts[webApplication.Id] = dictionary;
				}
				else
				{
					ULS.SendTraceTag(5787978u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "Some other thread filled in the AAM mapping setting for web application id : {0} name : {1}", webApplication.Id, webApplication.Name);
				}
			}
		}
		return alternateHosts[webApplication.Id];
	}

	private List<Uri> ExecuteSecurityTrimming(Dictionary<string, List<Uri>> UriPaths)
	{
		List<Uri> list = new List<Uri>();
		string name = "SocialSecurityTrimmer.ExecuteSecurityTrimming( " + UriPaths.Count.ToString(CultureInfo.InvariantCulture) + " URI(s) ):";
		checked
		{
			using (new SPMonitoredScope(name))
			{
				try
				{
					IEnumerator<string> enumerator = UriPaths.Keys.GetEnumerator();
					UrlsZoneConvertor urlsZoneConvertor = null;
					bool flag = SPContext.Current != null && SPContext.Current.Web != null;
					if (!flag)
					{
						ULS.SendTraceTag(2380112u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "ExecuteSecurityTrimming: Using SearchServiceProxy instead of Current Web Context");
					}
					else
					{
						urlsZoneConvertor = ((!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.WexUserProfileO15PortBugFix)) ? new UrlsZoneConvertor(SPContext.Current.Site, GetAlternateHosts(SPContext.Current.Site.WebApplication)) : new UrlsZoneConvertor());
						urlsZoneConvertor.ConvertAllUrlsToCurrentZone(enumerator);
						enumerator = urlsZoneConvertor.ConvertedUrlMap.Values.GetEnumerator();
					}
					string breakUrl = string.Empty;
					string firstUrl = null;
					List<string> list2 = new List<string>();
					while (breakUrl != null)
					{
						KeywordQuery keywordQuery = null;
						try
						{
							keywordQuery = ((!flag) ? new KeywordQuery(m_queryService) : new KeywordQuery(SPContext.Current.Web));
							int NumPaths = 0;
							string text = CreateSecurityTrimQuery(enumerator, firstUrl, out breakUrl, out NumPaths, keywordQuery.QueryProperties.QueryTextMaxLength);
							ULS.SendTraceTag(5787984u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "ExecuteSecurityTrimming: Query Text is : {0}", text);
							firstUrl = breakUrl;
							keywordQuery.Timeout = m_UserProfileApplicationProxy.SearchSecurityTrimmerTimeout;
							keywordQuery.WcfTimeout = keywordQuery.Timeout + 500;
							keywordQuery.QueryText = text;
							keywordQuery.RowLimit = UriPaths.Count;
							keywordQuery.SelectProperties.Add("path");
							keywordQuery.SelectProperties.Add("OriginalPath");
							keywordQuery.ClientType = "MySiteSecurityTrimmer";
							keywordQuery.BypassResultTypes = true;
							keywordQuery.EnableInterleaving = false;
							keywordQuery.EnableStemming = false;
							keywordQuery.ProcessBestBets = false;
							keywordQuery.EnableQueryRules = false;
							keywordQuery.EnableSorting = false;
							keywordQuery.TrimDuplicates = false;
							keywordQuery.ProcessPersonalFavorites = false;
							SearchExecutor searchExecutor = new SearchExecutor();
							ResultTableCollection resultTableCollection = null;
							string name2 = "SocialSecurityTrimmer.ExecuteSecurityTrimming.QueryExecute( " + NumPaths.ToString(CultureInfo.InvariantCulture) + " URI(s) ):";
							using (new SPMonitoredScope(name2))
							{
								resultTableCollection = searchExecutor.ExecuteQuery_Client(keywordQuery);
							}
							foreach (ResultTable item in resultTableCollection.Filter(resultTableCollection.QueryId, "TableType", KnownTableTypes.RelevantResults))
							{
								int num = ((item.Table != null && item.Table.Rows != null) ? item.Table.Rows.Count : 0);
								ULS.SendTraceTag(1705408u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "ExecuteSecurityTrimming: Processing ResultsTable . Total number of rows = {0}", num);
								foreach (DataRow row in item.Table.Rows)
								{
									ULS.SendTraceTag(1705409u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "ExecuteSecurityTrimming: Processing ResultsRow");
									if (ULS.ShouldTrace(ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose))
									{
										StringBuilder stringBuilder = new StringBuilder();
										for (int i = 0; i < item.FieldCount; i++)
										{
											stringBuilder.AppendFormat("{0}={1};", item.GetName(i), row[i].ToString());
										}
										ULS.SendTraceTag(1705410u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "ExecuteSecurityTrimming: ResultRow [{0}]", stringBuilder.ToString());
									}
									string text2 = ((string)row["path"]).ToUpper(CultureInfo.InvariantCulture);
									ULS.SendTraceTag(5787985u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "ExecuteSecurityTrimming: Processing ResultsTable . found path : {0}", text2);
									if (!flag)
									{
										if (UriPaths.TryGetValue(text2, out var _))
										{
											list.AddRange(UriPaths[text2]);
											continue;
										}
										ULS.SendTraceTag(1705411u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "Error: Url returned from Search differs form URI requested. TrimAway {0}", text2);
									}
									else
									{
										list2.Add(text2);
									}
								}
							}
							if (!flag)
							{
								continue;
							}
							foreach (string key in UriPaths.Keys)
							{
								if (list2.Contains(urlsZoneConvertor.ConvertedUrlMap[key]))
								{
									list.AddRange(UriPaths[key]);
									continue;
								}
								ULS.SendTraceTag(5787986u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "Error: Url returned from Search does not contain {0}", key);
							}
						}
						finally
						{
							keywordQuery?.Dispose();
						}
					}
				}
				catch (QueryThrottledException ex)
				{
					ULS.SendTraceTag(2484100u, ULSCat.msoulscat_WorkManagementService, ULSTraceLevel.High, "Security Trimming: Warning KeywordQuery Throttled: {0}", ex.ToString());
					throw;
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(1705412u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.High, "KeywordQuery Failed: {0}", ex2.ToString());
				}
			}
			return list;
		}
	}

	private static string AdjustURLToPath(string url)
	{
		url = UrlUtility.EnsureNoTrailingSlash(url);
		return SPHttpUtility.UrlKeyValueDecode(HttpEncodingUtility.UrlPathDecode(url)).Replace("\"", "\"\"").ToUpper(CultureInfo.InvariantCulture);
	}

	private static string CreateSecurityTrimQuery(IEnumerator<string> enumUrls, string firstUrl, out string breakUrl, out int NumPaths, int queryTextMaxLength)
	{
		breakUrl = null;
		NumPaths = 0;
		StringBuilder stringBuilder = new StringBuilder();
		checked
		{
			if (firstUrl != null)
			{
				stringBuilder.Append("path=\"" + firstUrl + "\" OR ");
				NumPaths++;
			}
			while (enumUrls.MoveNext())
			{
				string current = enumUrls.Current;
				if (stringBuilder.Length + current.Length + 7 < queryTextMaxLength)
				{
					stringBuilder.Append("path=\"" + enumUrls.Current + "\" OR ");
					NumPaths++;
					continue;
				}
				breakUrl = current;
				break;
			}
			stringBuilder.Remove(stringBuilder.Length - 4, 4);
			return stringBuilder.ToString();
		}
	}
}
