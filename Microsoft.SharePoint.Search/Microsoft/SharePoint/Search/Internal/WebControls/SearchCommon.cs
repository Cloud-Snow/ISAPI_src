using System;
using System.Collections;
using System.Globalization;
using System.IO;
using System.Web;
using System.Web.Caching;
using System.Xml;
using Microsoft.SharePoint.Search.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Search.Internal.WebControls;

internal sealed class SearchCommon
{
	internal const string m_csContentClassSPSSearchQuery = "urn:content-class:SPSSearchQuery";

	internal const string m_csContentClassSPSNewsListing = "urn:content-class:SPSListing:News";

	internal const string m_csContentClassSPSPeople = "urn:content-class:SPSPeople";

	internal const string m_csContentClassSPSCategory = "urn:content-classes:SPSCategory";

	internal const string m_csContentClassSPSListing = "urn:content-classes:SPSListing";

	internal const string m_csContentClassSPSListingPerson = "urn:content-classes:SPSPersonListing";

	internal const string m_csContentClassSPSListingText = "urn:content-classes:SPSTextListing";

	internal const string m_csContentClassSPSListingSite = "urn:content-classes:SPSSiteListing";

	internal const string m_csContentClassSPSListingSR = "urn:content-classes:SPSSiteRegistry";

	internal const string m_csContentClassSTSSite = "STS_Web";

	internal const string m_csContentClassSTSSiteCollection = "STS_Site";

	internal const string m_csContentClassSTSV1Team = "STS_V1_Team";

	internal const string m_csContentClassSTSV2Team = "STS_V2_Team";

	internal const string m_csContentClassSTSEvents = "STS_List_Events";

	internal const string m_csContentClassSTSTasks = "STS_List_Tasks";

	internal const string m_csContentClassSTSSurvey = "STS_List_Survey";

	internal const string m_csContentClassSTSXMLForm = "STS_List_XMLForm";

	internal const string m_csContentClassSTSAnnouncements = "STS_List_Announcements";

	internal const string m_csContentClassSTSPictureLibrary = "STS_List_PictureLibrary";

	internal const string m_csContentClassSTSDocLibrary = "STS_List_DocumentLibrary";

	internal const string m_csContentClassSTSDocLibraryItems = "STS_ListItem_DocumentLibrary";

	internal const string m_csContentClassSTSPictureItem = "STS_ListItem_PictureLibrary";

	internal const string m_csContentClassSTSDiscussions = "STS_List_DiscussionBoard";

	internal const string m_csContentClassSTSContacts = "STS_List_Contacts";

	internal const string m_csContentClassSTSListBase = "STS_List";

	internal const string m_csContentClassSTSListing = "STS_List";

	internal const string m_csContentClassSTSListingLinks = "STS_List_Links";

	internal const string m_csContentCLassSTSListItem = "STS_ListItem";

	internal const string SearchboxQueryToken = "{searchboxquery}";

	internal const string SearchboxQueryTokenRegex = "\\{searchboxquery\\}|\\[searchboxquery\\]";

	internal const string SearchCenterUrlToken = "{searchcenterurl}";

	internal const string SearchCenterUrlTokenRegex = "\\{searchcenterurl\\}";

	internal const string DefaultPagesListNameToken = "{defaultpageslistname}";

	internal const string DefaultPagesListNameTokenRegex = "\\{defaultpageslistname\\}";

	internal const string ContextUrlToken = "{contexturl}";

	internal const string ContextUrlTokenRegex = "\\{contexturl\\}";

	internal const string m_csQIKeyword = "k";

	internal const string m_csQIRankingModelID = "rm";

	internal const string QIQueryLanguageID = "ql";

	internal const string QIHasSort = "hs";

	internal const string QIExpandSubstrate = "e";

	internal const string m_csQIAppendedQuery = "a";

	internal const string m_csQIScopes = "s";

	internal const string m_csQIContextualScope = "cs";

	internal const string m_csQIRealScopeName = "rs";

	internal const string m_csQIWhereAndCondition = "w";

	internal const string m_csQIContextualScopeUrl = "u";

	internal const string m_csQIStartAt = "start";

	internal const string m_csQIView = "v";

	internal const string m_csSrhdcConsumerGroupName = "Default";

	internal const string m_csSrhdcConsumerGroup = "CG_";

	internal const string QISuggestedQuery = "sq";

	internal const string m_csSrhdcObj = "WSSSRHDC_";

	internal const string m_csPriWebPart = "SRPRWP";

	internal const string m_csQSSite = "site";

	internal const string m_csQSAuthor = "author";

	internal const string m_csQSItem = "item";

	internal const string m_csRelevance = "relevance";

	internal const string m_csDate = "date";

	internal const string m_csName = "name";

	internal const string m_csDateTimeType = "System.DateTime";

	internal const string m_csStringType = "System.String";

	internal const string m_MainPeopleRankingModelID = "D9BFB1A1-9036-4627-83B2-BBD9983AC8A1";

	internal const string m_MainPeopleSocialDistanceRankingModelID = "4790B250-E2AF-4E4A-8136-600739EE3163";

	internal const string m_NameRankingModelID = "0BBA4D7D-4F2C-4086-975A-8F9D2B6C6D53";

	internal const string m_NameSocialDistanceRankingModelID = "5DF7BA10-55D6-4da1-B55F-896F7BCB486B";

	internal const string m_ExpertiseRankingModelID = "C8BDD081-7379-4c71-AAC8-61B6AA6E25A6";

	internal const string m_ExpertiseSocialDistanceRankingModelID = "02B657FE-924F-4b2b-BB91-4A12BAF9929A";

	internal const string m_csEnhancedFeatureScopeKey = "SRCH_ENH_FTR_SCOPE";

	internal const string m_csEnhancedFeatureUrlKey = "SRCH_ENH_FTR_URL";

	internal const string m_csEnhancedFeatureUrlWebKey = "SRCH_ENH_FTR_URL_WEB";

	internal const string m_csEnhancedFeatureUrlSiteKey = "SRCH_ENH_FTR_URL_SITE";

	internal const string m_csSiteDropDownModeKey = "SRCH_SITE_DROPDOWN_MODE";

	internal const string m_csSharedSearchBoxSettings = "SRCH_SB_SET";

	internal const string m_csSharedSearchBoxSettingsWeb = "SRCH_SB_SET_WEB";

	internal const string m_csSharedSearchBoxSettingsSite = "SRCH_SB_SET_SITE";

	internal const string m_strItemIconsListCacheKey = "SEARCHCACHE_KEY_ITEMIconsList";

	internal const int m_currentVersion = 4;

	internal static string m_csDefaultIconImg = "generaldocument.gif";

	internal static string FolderIconImg = "folder.gif";

	internal static string ImageIconImg = "imageresult_16x16.png";

	internal static string HtmlIconImg = "html16.png";

	internal static string[] m_csQIScopesArr = new string[5] { "s1", "s2", "s3", "s4", "s5" };

	internal static string[] m_csQIContextualScopeUrlArr = new string[5] { "u1", "u2", "u3", "u4", "u5" };

	internal static string[] m_csQIStartAtArr = new string[5] { "start1", "start2", "start3", "start4", "start5" };

	internal static string[] m_csQIViewArr = new string[5] { "v1", "v2", "v3", "v4", "v5" };

	internal static string[] m_csQIContextualScopeArr = new string[5] { "cs1", "cs2", "cs3", "cs4", "cs5" };

	internal static string[] m_csQIRankingModelIDArr = new string[5] { "rm1", "rm2", "rm3", "rm4", "rm5" };

	internal static string[] QIQueryLanguageIDArr = new string[5] { "ql1", "ql2", "ql3", "ql4", "ql5" };

	internal static string[] QIHasSortArr = new string[5] { "hs1", "hs2", "hs3", "hs4", "hs5" };

	internal static char[] MultiValuePropDilimitors = new char[1] { ';' };

	internal static string m_strIconsUrlPath = "/" + WebPartPlatform.Current.SharedImagePathRelativeToSite;

	internal static bool IsBrowserIE(HttpBrowserCapabilities brc)
	{
		return brc.Type.IndexOf("IE") >= 0;
	}

	internal static string GetItemIconUrl(Cache cache, string strContentclass, string strFileName, bool isDocument, int iPixelSize, out string strIconDescription)
	{
		try
		{
			string text = null;
			text = "Srch_";
			string text2 = "_FileExtension";
			string text3 = text + "Default" + text2;
			int num = 0;
			Hashtable cachedIconNamesHashTable = GetCachedIconNamesHashTable(cache);
			strIconDescription = WebPartPlatform.Current.GetLocResourceString(LocStringId.QueryBase_ImageIconAlternateText_Label);
			if (cachedIconNamesHashTable == null || cachedIconNamesHashTable.Count < 0)
			{
				return string.Empty;
			}
			string text4 = null;
			string text5 = null;
			if (!string.IsNullOrEmpty(strContentclass))
			{
				switch (strContentclass)
				{
				default:
					text4 = strContentclass.Replace(':', '-').Replace("#", "-") + iPixelSize + ".gif";
					break;
				case "STS_List_Contacts":
					text4 = "itcontct.png";
					break;
				case "urn:content-class:SPSPeople":
					text4 = "imnhdr.gif";
					break;
				case "urn:content-classes:SPSCategory":
					text4 = "cat.gif";
					break;
				case "urn:content-classes:SPSListing":
				case "urn:content-classes:SPSPersonListing":
				case "urn:content-classes:SPSTextListing":
				case "urn:content-classes:SPSSiteListing":
					text4 = strContentclass.Replace(':', '-').Replace("#", "-") + iPixelSize + ".gif";
					break;
				case "STS_V1_Team":
				case "STS_V2_Team":
				case "STS_Site":
				case "STS_Web":
					text4 = "siteicon_16x16.png";
					break;
				case "STS_List_Announcements":
					text4 = "itann.png";
					break;
				case "STS_ListItem_PictureLibrary":
					text4 = ImageIconImg;
					break;
				case "STS_List_DiscussionBoard":
					text4 = "itdisc.png";
					break;
				case "STS_List_DocumentLibrary":
					text4 = "itdl.png";
					break;
				case "STS_List_Events":
					text4 = "itevent.png";
					break;
				case "STS_List_Links":
					text4 = "itlink.png";
					break;
				case "STS_List_PictureLibrary":
					text4 = "itil.png";
					break;
				case "STS_List_Tasks":
					text4 = "ittask.png";
					break;
				case "STS_List_Survey":
					text4 = "itsurvey.png";
					break;
				case "STS_List_XMLForm":
					text4 = "itgen.png";
					break;
				case "urn:content-class:SPSSearchQuery":
					text4 = "searchqry.gif";
					break;
				case "urn:content-class:SPSListing:News":
					text4 = "newslisting.gif";
					break;
				}
			}
			if (text4 != null && text4.Length > 0)
			{
				if (cachedIconNamesHashTable.Contains(text4))
				{
					text3 = text + strContentclass + text2;
					strIconDescription = StringResourceManager.GetStringByStringId(text3);
					if (string.IsNullOrEmpty(strIconDescription))
					{
						if (strContentclass.IndexOf("STS_List") == 0)
						{
							text3 = text + "STS_List" + text2;
							strIconDescription = StringResourceManager.GetStringByStringId(text3);
						}
						else
						{
							text3 = text + "Default" + text2;
							strIconDescription = StringResourceManager.GetStringByStringId(text3);
						}
					}
					return m_strIconsUrlPath + text4;
				}
				if ("STS_ListItem_DocumentLibrary" != strContentclass)
				{
					if (strContentclass.IndexOf("STS_ListItem") == 0 && !isDocument)
					{
						text4 = "STS_ListItem".Replace(':', '-').Replace("#", "-") + iPixelSize + ".gif";
						text3 = text + strContentclass + text2;
						strIconDescription = StringResourceManager.GetStringByStringId(text3);
						if (strContentclass.IndexOf("STS_List_PictureLibrary") == 0)
						{
							text4 = ImageIconImg;
						}
						if (string.IsNullOrEmpty(strIconDescription))
						{
							text3 = text + "STS_ListItem" + text2;
							strIconDescription = StringResourceManager.GetStringByStringId(text3);
						}
						if (cachedIconNamesHashTable.Contains(text4))
						{
							return m_strIconsUrlPath + text4;
						}
					}
					else if (strContentclass.IndexOf("STS_List") == 0 && !isDocument)
					{
						text4 = "itgen.png";
						text3 = text + "STS_List" + text2;
						strIconDescription = StringResourceManager.GetStringByStringId(text3);
						return m_strIconsUrlPath + text4;
					}
				}
			}
			if (!string.IsNullOrEmpty(strFileName))
			{
				if (strFileName != null && (strFileName.EndsWith("/") || strFileName.EndsWith("\\")))
				{
					return m_strIconsUrlPath + m_csDefaultIconImg;
				}
				text5 = strFileName.Replace("\\", "/");
				int num2 = 0;
				int num3 = text5.Length - 1;
				if (num3 - num2 <= 1)
				{
					return m_strIconsUrlPath + m_csDefaultIconImg;
				}
				num = text5.LastIndexOf('?');
				if (num > 0)
				{
					num3 = num - 1;
				}
				if (text5[num3] == '/')
				{
					text3 = text + "Folder" + text2;
					strIconDescription = StringResourceManager.GetStringByStringId(text3);
					return m_strIconsUrlPath + FolderIconImg;
				}
				int num4 = text5.IndexOf("://", num2, num3 - num2 + 1);
				if (num4 >= 0)
				{
					num2 = num4 + 3;
					int num5 = text5.IndexOf("/", num2, num3 - num2 + 1);
					if (num5 < 0)
					{
						if (strFileName.IndexOf("http://") == 0 || strFileName.IndexOf("http:s//") == 0)
						{
							text3 = text + "WebPage" + text2;
							strIconDescription = StringResourceManager.GetStringByStringId(text3);
							return m_strIconsUrlPath + HtmlIconImg;
						}
						return m_strIconsUrlPath + m_csDefaultIconImg;
					}
					num2 = num5;
				}
				int num6 = text5.LastIndexOf("/", num3, num3 - num2 + 1);
				if (num6 >= 0)
				{
					num2 = num6 + 1;
				}
				int num7 = text5.LastIndexOf('.', num3, num3 - num2 + 1);
				if (-1 == num7)
				{
					if (strFileName.IndexOf("http://") == 0 || strFileName.IndexOf("https://") == 0)
					{
						text3 = text + "WebPage" + text2;
						strIconDescription = StringResourceManager.GetStringByStringId(text3);
						return m_strIconsUrlPath + HtmlIconImg;
					}
					return m_strIconsUrlPath + FolderIconImg;
				}
				num2 = num7 + 1;
				int num8 = text5.LastIndexOf('#', num3, num3 - num2 + 1);
				if (num8 > 0)
				{
					num3 = num8 - 1;
				}
				text5 = text5.Substring(num2, num3 - num2 + 1);
			}
			bool flag = string.IsNullOrEmpty(text5);
			if (!flag && (string.Equals(text5, "htm", StringComparison.OrdinalIgnoreCase) || string.Equals(text5, "html", StringComparison.OrdinalIgnoreCase) || string.Equals(text5, "asp", StringComparison.OrdinalIgnoreCase) || string.Equals(text5, "aspx", StringComparison.OrdinalIgnoreCase)))
			{
				if ("STS_ListItem_DocumentLibrary" == strContentclass && num > 0)
				{
					text3 = text + "STS_ListItem" + text2;
					strIconDescription = StringResourceManager.GetStringByStringId(text3);
					return m_strIconsUrlPath + "sts_listitem16.gif";
				}
				text3 = text + "WebPage" + text2;
				strIconDescription = StringResourceManager.GetStringByStringId(text3);
				return m_strIconsUrlPath + HtmlIconImg;
			}
			if (!flag && (string.Equals(text5, "bmp", StringComparison.OrdinalIgnoreCase) || string.Equals(text5, "psd", StringComparison.OrdinalIgnoreCase) || string.Equals(text5, "gif", StringComparison.OrdinalIgnoreCase) || string.Equals(text5, "jpe", StringComparison.OrdinalIgnoreCase) || string.Equals(text5, "jpeg", StringComparison.OrdinalIgnoreCase) || string.Equals(text5, "jpg", StringComparison.OrdinalIgnoreCase) || string.Equals(text5, "png", StringComparison.OrdinalIgnoreCase) || string.Equals(text5, "tif", StringComparison.OrdinalIgnoreCase) || string.Equals(text5, "tiff", StringComparison.OrdinalIgnoreCase) || string.Equals(text5, "jfjf", StringComparison.OrdinalIgnoreCase)))
			{
				text3 = text + "Image" + text2;
				strIconDescription = StringResourceManager.GetStringByStringId(text3);
				return m_strIconsUrlPath + ImageIconImg;
			}
			if (!flag)
			{
				if (cachedIconNamesHashTable.Contains(text5))
				{
					text3 = text + text5.ToLowerInvariant() + text2;
					strIconDescription = StringResourceManager.GetStringByStringId(text3);
					return m_strIconsUrlPath + cachedIconNamesHashTable[text5];
				}
				return m_strIconsUrlPath + m_csDefaultIconImg;
			}
			text3 = text + "Folder" + text2;
			strIconDescription = StringResourceManager.GetStringByStringId(text3);
			return m_strIconsUrlPath + FolderIconImg;
		}
		catch (Exception)
		{
			strIconDescription = StringResourceManager.GetStringByStringId("Srch_Default_FileExtension");
			return m_strIconsUrlPath + m_csDefaultIconImg;
		}
	}

	public static Hashtable GetCachedIconNamesHashTable(Cache currentCache)
	{
		Hashtable cachedIconNamesHashTableInternal = GetCachedIconNamesHashTableInternal(currentCache);
		if (cachedIconNamesHashTableInternal == null)
		{
			LoadIconNamesInCache(currentCache);
		}
		return GetCachedIconNamesHashTableInternal(currentCache);
	}

	internal static Hashtable GetCachedIconNamesHashTableInternal(Cache currentCache)
	{
		if (currentCache == null)
		{
			return null;
		}
		return currentCache["SEARCHCACHE_KEY_ITEMIconsList"] as Hashtable;
	}

	public static void LoadIconNamesInCache(Cache currentCache)
	{
		Hashtable cachedIconNamesHashTableInternal = GetCachedIconNamesHashTableInternal(currentCache);
		if (cachedIconNamesHashTableInternal != null)
		{
			return;
		}
		cachedIconNamesHashTableInternal = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
		string text = HttpContext.Current.Server.MapPath(m_strIconsUrlPath);
		try
		{
			DirectoryInfo directoryInfo = new DirectoryInfo(text);
			FileInfo[] files = directoryInfo.GetFiles();
			foreach (FileInfo fileInfo in files)
			{
				if (!cachedIconNamesHashTableInternal.Contains(fileInfo.Name))
				{
					cachedIconNamesHashTableInternal.Add(fileInfo.Name, fileInfo.FullName);
				}
			}
			string text2 = SPUtility.GetVersionedGenericSetupPath("template\\xml", SPUtility.ContextCompatibilityLevel) + "\\docicon.xml";
			string s;
			using (StreamReader streamReader = new StreamReader(text2))
			{
				s = streamReader.ReadToEnd();
			}
			using (XmlReader xmlReader = XmlReader.Create(new StringReader(s)))
			{
				bool flag = false;
				while (xmlReader.Read())
				{
					if (xmlReader.LocalName == "ByExtension")
					{
						flag = true;
					}
					else if (xmlReader.LocalName == "Mapping")
					{
						string text3 = null;
						string text4 = null;
						if (xmlReader.MoveToAttribute("Key"))
						{
							text3 = xmlReader.Value;
						}
						if (xmlReader.MoveToAttribute("Value"))
						{
							text4 = xmlReader.Value;
						}
						if (text4 != null && text3 != null && flag)
						{
							cachedIconNamesHashTableInternal.Add(text3, text4);
						}
					}
				}
			}
			string[] filenames = new string[2] { text, text2 };
			currentCache.Insert("SEARCHCACHE_KEY_ITEMIconsList", cachedIconNamesHashTableInternal, new CacheDependency(filenames));
		}
		catch (Exception)
		{
		}
	}

	internal static SPTimeZone GetCurrentTimeZone()
	{
		if (HttpContext.Current != null)
		{
			SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
			if (contextWeb != null)
			{
				SPUser currentUser = contextWeb.CurrentUser;
				if (currentUser != null && currentUser.RegionalSettings != null && currentUser.RegionalSettings.TimeZone != null)
				{
					return currentUser.RegionalSettings.TimeZone;
				}
				if (contextWeb.RegionalSettings != null)
				{
					return contextWeb.RegionalSettings.TimeZone;
				}
			}
		}
		return null;
	}

	internal static CultureInfo GetDisplayCulture(SPWeb spWeb, SPUser spuser)
	{
		if (spuser != null && spuser.RegionalSettings != null)
		{
			return new CultureInfo((int)spuser.RegionalSettings.LocaleId);
		}
		if (spWeb != null)
		{
			return spWeb.Locale;
		}
		return CultureInfo.CurrentCulture;
	}
}
