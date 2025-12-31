using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Permissions;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;
using System.Xml.Xsl;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.Office.Server.Security;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.IdentityModel;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Query;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class SearchAlertHandler : IAlertNotifyHandler, IAlertUpdateHandler
{
	internal const int maximumAlertNotificationQuota = 1000;

	private const string UserIdentityPropertyName = "UserIdentity";

	private const string UserO14AlertUpgradeInfoPropertyName = "UserO14AlertUpgradeInfo_";

	private const string MagicLinkParam = "UpgradeSearchAlerts";

	internal const string SearchAlertsParam = "SearchAlerts";

	internal const string UpgradeNotificationLinkFormat = "<a href=\"{0}\" title=\"{1}\">{2}</a>";

	internal const string UpgradeNotificationBodyFormat = "<p style=\"font-family:calibri;color:#4e5453;\">{0}<br/><br/>{1}<br/><br/>{2}<br/><br/>{3}</p>";

	internal static string _searchTemplateName = "OSS.Search";

	internal static string _strSearchTemplateXml = "\r\n            <AlertTemplate Type=\"Custom\" Name=\"" + _searchTemplateName + "\" AlwaysNotify=\"True\" DefaultTitle=\"Search\">\r\n                <EventTypes IsVisible=\"True\">\r\n                    <EventType Mask=\"0x1\" Selected=\"true\">$Resources:Microsoft.Office.Server.Search,SearchResults_ATEventDiscovered;</EventType>\r\n                    <EventType Mask=\"0x2\">$Resources:Microsoft.Office.Server.Search,SearchResults_ATEventModified;</EventType>\r\n                    <EventType Mask=\"0xFFFFFFFF\">$Resources:Microsoft.Office.Server.Search,SearchResults_ATEventAll;</EventType>\r\n                </EventTypes>\r\n                <DeliveryChannels VisibleChannels=\"0x1\" SelectedChannel=\"0x1\"/>\r\n                <Frequency IsVisible=\"true\" ShowImmediate=\"false\" ShowDaily=\"true\" ShowWeekly=\"true\" ShowTime=\"false\" DefaultFrequency=\"Daily\"/>\r\n                <Filters IsVisible=\"false\"/>\r\n                <Properties>\r\n                    <NotificationHandlerAssembly>" + typeof(Microsoft.Office.Server.Search.Query.SearchAlertHandler).Assembly.FullName + "</NotificationHandlerAssembly>\r\n                    <NotificationHandlerClassName>" + typeof(Microsoft.Office.Server.Search.Query.SearchAlertHandler).FullName + "</NotificationHandlerClassName> \r\n                    <NotificationHandlerProperties></NotificationHandlerProperties>\r\n                    <UpdateHandlerAssembly>" + typeof(Microsoft.Office.Server.Search.Query.SearchAlertHandler).Assembly.FullName + "</UpdateHandlerAssembly>\r\n                    <UpdateHandlerClassName>" + typeof(Microsoft.Office.Server.Search.Query.SearchAlertHandler).FullName + "</UpdateHandlerClassName> \r\n                    <UpdateHandlerProperties></UpdateHandlerProperties>\r\n                </Properties>\r\n            </AlertTemplate>";

	private static string hardCodedDefaultAlertResultsXSL;

	private static Dictionary<string, XslCompiledTransform> compiledTransformations = null;

	private static object compiledTransformationsLock = null;

	private static object alertNotificationFormatVersionCacheLock = null;

	private static Dictionary<string, int> alertNotificationFormatVersionCache = null;

	private static object CompiledTransformationsLock
	{
		get
		{
			if (compiledTransformationsLock == null)
			{
				object value = new object();
				Interlocked.CompareExchange(ref compiledTransformationsLock, value, null);
			}
			return compiledTransformationsLock;
		}
	}

	private static Dictionary<string, XslCompiledTransform> CompiledTransformations
	{
		get
		{
			if (compiledTransformations == null)
			{
				lock (CompiledTransformationsLock)
				{
					if (compiledTransformations == null)
					{
						compiledTransformations = new Dictionary<string, XslCompiledTransform>();
					}
				}
			}
			return compiledTransformations;
		}
	}

	private static object AlertNotificationFormatVersionCacheLock
	{
		get
		{
			if (alertNotificationFormatVersionCacheLock == null)
			{
				object value = new object();
				Interlocked.CompareExchange(ref alertNotificationFormatVersionCacheLock, value, null);
			}
			return alertNotificationFormatVersionCacheLock;
		}
	}

	private static Dictionary<string, int> AlertNotificationFormatVersionCache
	{
		get
		{
			if (alertNotificationFormatVersionCache == null)
			{
				lock (AlertNotificationFormatVersionCacheLock)
				{
					if (alertNotificationFormatVersionCache == null)
					{
						alertNotificationFormatVersionCache = new Dictionary<string, int>();
					}
				}
			}
			return alertNotificationFormatVersionCache;
		}
	}

	private static string HardCodedDefaultAlertResultsXSL
	{
		get
		{
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(hardCodedDefaultAlertResultsXSL))
			{
				ULS.SendTraceTag(1719153786u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "Modifying the HardCodedDefaultAlertResultsXSL string");
				lock (CompiledTransformationsLock)
				{
					if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(hardCodedDefaultAlertResultsXSL))
					{
						string replacement = "<span/>";
						hardCodedDefaultAlertResultsXSL = string.Format(CultureInfo.InvariantCulture, "<xsl:stylesheet version=\"1.0\" \r\n    xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" \r\n    xmlns:srwrt=\"http://schemas.microsoft.com/WebParts/v3/searchresults/runtime\"\r\n    xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\">\r\n<xsl:output method=\"xml\" indent=\"no\"/>\r\n<xsl:param name=\"AlertFrequencyText\" />\r\n<xsl:param name=\"DelAlertLink\" />\r\n<xsl:param name=\"DelAlertLinkText\" />\r\n<xsl:param name=\"EditAlertLink\" />\r\n<xsl:param name=\"EditAlertLinkText\" />\r\n<xsl:param name=\"MngAlertLink\" />\r\n<xsl:param name=\"MngAlertLinkText\" />\r\n<xsl:param name=\"AlertQuerySearchResultLink\" />\r\n<xsl:param name=\"AlertQuerySearchResultLinkText\" />\r\n<xsl:param name=\"NewResultsText\" />\r\n<xsl:param name=\"ChangedResultsText\" />\r\n<xsl:param name=\"PageDirection\" />\r\n<xsl:param name=\"IdPrefix\">alert</xsl:param>\r\n<xsl:param name=\"CreatedByText\" />\r\n<xsl:param name=\"ModifiedByText\" />\r\n\r\n<!-- Main body template.  -->\r\n<xsl:template name=\"dvt_1.body\">\r\n<div class=\"alerts-TopTitleBar\">\r\n  <nobr>\r\n    <span class=\"alerts-TopTitleTxt\">\r\n      <xsl:value-of select=\"$AlertFrequencyText\" />\r\n    </span>\r\n  </nobr>\r\n</div>\r\n<br/>\r\n<div class=\"alerts-LinksBar\">\r\n  <nobr>\r\n    <span class=\"alerts-LinksTxt\"> \r\n      <a href=\"{{$DelAlertLink}}\"><xsl:value-of select=\"$DelAlertLinkText\" /></a>    |\r\n      <a href=\"{{$EditAlertLink}}\"><xsl:value-of select=\"$EditAlertLinkText\" /></a>    |\r\n      <a href=\"{{$MngAlertLink}}\"><xsl:value-of select=\"$MngAlertLinkText\" /></a>    |\r\n      <a href=\"{{$AlertQuerySearchResultLink}}\"><xsl:value-of select=\"$AlertQuerySearchResultLinkText\" /></a>\r\n    </span>\r\n  </nobr>\r\n</div>\r\n<br/>\r\n<xsl:apply-templates />\r\n</xsl:template>\r\n\r\n<xsl:template match=\"All_Results/NewResults\">\r\n<div class=\"alerts-ChangeBar\">\r\n <nobr>\r\n  <span class=\"alerts-ChangeTxt\">\r\n    <xsl:value-of select=\"$NewResultsText\" />\r\n  </span>\r\n </nobr>\r\n</div>\r\n<br/>\r\n<xsl:apply-templates select=\"Result\">\r\n  <xsl:with-param name=\"newalert\" select=\"1\" />\r\n</xsl:apply-templates>\r\n</xsl:template>\r\n\r\n<xsl:template match=\"All_Results/ChangedResults\"> \r\n<div class=\"alerts-ChangeBar\">\r\n <nobr>\r\n  <span class=\"alerts-ChangeTxt\">\r\n    <xsl:value-of select=\"$ChangedResultsText\" />\r\n  </span>\r\n </nobr>\r\n</div>\r\n<br/>\r\n<xsl:apply-templates select=\"Result\">\r\n  <xsl:with-param name=\"newalert\" select=\"0\" />\r\n</xsl:apply-templates>\r\n</xsl:template><!-- This template is called for each result -->\r\n\r\n<xsl:template match=\"Result\"> \r\n  <xsl:param name=\"newalert\" /> \r\n\r\n  <div class=\"srch-Title\">\r\n    <a>\r\n        <xsl:attribute name=\"href\">\r\n          <xsl:value-of  select=\"url\"/>\r\n        </xsl:attribute>\r\n        <xsl:attribute name=\"title\">\r\n          <xsl:value-of select=\"title\"/>\r\n        </xsl:attribute>\r\n        <xsl:value-of select=\"title\"/>\r\n    </a>\r\n  </div>\r\n  <div class=\"srch-Metadata\">\r\n     <xsl:call-template name=\"DisplayAuthors\">\r\n       <xsl:with-param name=\"newalert\" select=\"$newalert\" />\r\n     </xsl:call-template>   \r\n     <xsl:call-template name=\"DisplayDate\">\r\n       <xsl:with-param name=\"newalert\" select=\"$newalert\" />\r\n     </xsl:call-template>        \r\n  </div>\r\n  <br/>\r\n</xsl:template>\r\n\r\n<xsl:template name=\"DisplayAuthors\">\r\n  <xsl:param name=\"newalert\" />\r\n\r\n  <xsl:variable name=\"AlertNamePresent\" select=\"(number($newalert) &gt; 0 and string-length(displayauthor) &gt; 0) or (number($newalert) &lt; 1 and string-length(modifiedby) &gt; 0)\" />\r\n\r\n  <xsl:if test=\"$AlertNamePresent\">\r\n   <xsl:choose>\r\n    <xsl:when test=\"number($newalert) &gt; 0\">\r\n      <xsl:value-of select=\"$CreatedByText\" />\r\n    </xsl:when>\r\n    <xsl:otherwise>\r\n      <xsl:value-of select=\"$ModifiedByText\" />\r\n    </xsl:otherwise>\r\n   </xsl:choose>\r\n   <xsl:text disable-output-escaping=\"yes\">&#8194;</xsl:text>\r\n   <xsl:choose>\r\n    <xsl:when test=\"number($newalert) &gt; 0\">\r\n      <xsl:call-template name=\"DisplayNames\">\r\n        <xsl:with-param name=\"author\" select=\"displayauthor\" />\r\n      </xsl:call-template>   \r\n    </xsl:when>\r\n    <xsl:otherwise>\r\n      <xsl:call-template name=\"DisplayNames\">\r\n        <xsl:with-param name=\"author\" select=\"modifiedby\" />\r\n      </xsl:call-template>   \r\n    </xsl:otherwise>\r\n   </xsl:choose>\r\n  </xsl:if>\r\n</xsl:template>\r\n\r\n<xsl:template name=\"DisplayNames\">\r\n  <xsl:param name=\"author\" />\r\n  <xsl:choose>\r\n    <xsl:when test=\"string-length($author) &gt; 50\">\r\n      <xsl:value-of select=\"substring($author,1,47)\"/>\r\n      <xsl:text disable-output-escaping=\"yes\">&#46;</xsl:text> \r\n      <xsl:text disable-output-escaping=\"yes\">&#46;</xsl:text> \r\n      <xsl:text disable-output-escaping=\"yes\">&#46;</xsl:text> \r\n    </xsl:when>\r\n    <xsl:otherwise>\r\n      <xsl:value-of select=\"$author\"/>\r\n    </xsl:otherwise>\r\n  </xsl:choose>\r\n</xsl:template>\r\n\r\n<xsl:template name=\"DisplayDate\">\r\n  <xsl:param name=\"newalert\" /> \r\n\r\n  <xsl:if test=\"string-length(write) &gt; 0\"> \r\n    <xsl:variable name=\"AlertNamePresent\" select=\"(number($newalert) &gt; 0 and string-length(displayauthor) &gt; 0) or (number($newalert) &lt; 1 and string-length(modifiedby) &gt; 0)\" />\r\n    <xsl:if test=\"$AlertNamePresent\"> \r\n      <xsl:text disable-output-escaping=\"yes\">,&#8195;</xsl:text> \r\n    </xsl:if>    \r\n    <xsl:value-of select=\"write\"/>      \r\n  </xsl:if>\r\n</xsl:template>\r\n<!-- XSL transformation starts here -->\r\n<xsl:template match=\"/\">\r\n\r\n<HTML DIR=\"{{$PageDirection}}\">\r\n\r\n<HEAD>\r\n    <STYLE>\r\n        BODY {{ margin-top:20px; margin-left:20px; margin-right:10px; }}\r\n    </STYLE>\r\n</HEAD>\r\n\r\n<BODY> <!-- bgcolor=\"#eaeaea\">-->\r\n\r\n<STYLE>\r\n    .alerts-LinksBar\r\n    {{\r\n        padding-left: 0px;\r\n        padding-right: 7px;\r\n        padding-top: 10px;\r\n        padding-bottom: 20px;\r\n    }}\r\n    .alerts-LinksTxt {{\r\n        FONT-SIZE: 11px; MARGIN: 0px 0px 0px; COLOR: #c6c6c6; FONT-FAMILY: Segoe UI; TEXT-TRANSFORM: uppercase\r\n    }}\r\n\r\n    .alerts-LinksTxt A:link {{\r\n        COLOR: #666666; TEXT-DECORATION: none\r\n    }}\r\n    .alerts-LinksTxt A:visited {{\r\n        COLOR: #004D85; TEXT-DECORATION: underline\r\n    }}\r\n    .alerts-LinksTxt A:hover {{\r\n        COLOR: #0072C6; TEXT-DECORATION: underline\r\n    }}\r\n    .alerts-LinksTxt A:active {{\r\n        COLOR: #004D85; TEXT-DECORATION: underline\r\n    }}\r\n\r\n    .alerts-ChangeBar {{\r\n        padding-left: 0px;\r\n        padding-right: 7px;\r\n        padding-top: 10px;\r\n        padding-bottom: 10px;\r\n    }}\r\n    .alerts-ChangeTxt {{\r\n        FONT-SIZE: 19px; MARGIN: 0px 0px 0px; COLOR: #444444; FONT-FAMILY: Segoe UI Semilight;\r\n    }}\r\n\r\n    .alerts-TopTitleBar {{\r\n        padding-left: 0px;\r\n        padding-right: 7px;\r\n        padding-top: 8px;\r\n        padding-bottom: 0px;\r\n        MARGIN: 0px 0px 0px;\r\n    }}\r\n    .alerts-TopTitleTxt {{\r\n        FONT-SIZE: 36px; MARGIN: 0px 0px 0px; COLOR: #262626; FONT-FAMILY: Segoe UI Light;\r\n    }}\r\n        \r\n    .srch-Title {{\r\n        FONT-SIZE: 13px; FONT-FAMILY: Segoe UI;  TEXT-DECORATION: none\r\n    }}\r\n    .srch-Title A:link {{\r\n        COLOR: #0072C6; TEXT-DECORATION: none\r\n    }}\r\n    .srch-Title A:visited {{\r\n        COLOR: #663399; TEXT-DECORATION: none\r\n    }}\r\n    .srch-Title A:hover {{\r\n        TEXT-DECORATION: underline\r\n    }}\r\n    .srch-Title A:active {{\r\n        COLOR: #004D85; TEXT-DECORATION: underline\r\n    }}\r\n\r\n    .srch-Metadata {{\r\n        padding-top: 5px;\r\n        padding-bottom: 22px;\r\n        COLOR: #777777; FONT-SIZE: 11px; FONT-FAMILY: Segoe UI;\r\n    }}\r\n        \r\n</STYLE>\r\n  <xsl:call-template name=\"dvt_1.body\"/>\r\n</BODY>\r\n\r\n</HTML>\r\n </xsl:template> \r\n\r\n<!-- End of Stylesheet -->\r\n</xsl:stylesheet>");
						Regex regex = new Regex("<\\s*img(\\s*|\\s.*?)(/|>.*?</\\s*img\\s*)>", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);
						hardCodedDefaultAlertResultsXSL = regex.Replace(hardCodedDefaultAlertResultsXSL, replacement);
					}
				}
			}
			return hardCodedDefaultAlertResultsXSL;
		}
	}

	private static SearchServiceApplicationProxy GetServiceApplicationProxy(SPSite site)
	{
		SPServiceContext context = SPServiceContext.GetContext(site);
		return SearchServiceApplicationProxy.GetProxy(context) as SearchServiceApplicationProxy;
	}

	private static XslCompiledTransform GetXsltTransform(SearchServiceApplicationProxy proxy, AlertManagerInfo alertManagerInfo, SPWeb web)
	{
		string text = web.Language.ToString(CultureInfo.InvariantCulture);
		string key = proxy.Id.ToString() + text;
		string text2 = null;
		int searchAlertNotificationFormatVersion = alertManagerInfo.SearchAlertNotificationFormatVersion;
		int value = 0;
		if (!AlertNotificationFormatVersionCache.TryGetValue(key, out value))
		{
			lock (AlertNotificationFormatVersionCacheLock)
			{
				AlertNotificationFormatVersionCache[key] = value;
			}
		}
		if (value != searchAlertNotificationFormatVersion)
		{
			text2 = proxy.GetSearchAlertNotificationFormat();
			lock (CompiledTransformationsLock)
			{
				CompiledTransformations.Remove(key);
			}
			lock (AlertNotificationFormatVersionCacheLock)
			{
				AlertNotificationFormatVersionCache[key] = searchAlertNotificationFormatVersion;
			}
		}
		XslCompiledTransform value2 = null;
		lock (CompiledTransformationsLock)
		{
			if (CompiledTransformations.TryGetValue(key, out value2) && value2 != null)
			{
				return value2;
			}
		}
		if (text2 == null || text2.Trim().Length == 0)
		{
			text2 = HardCodedDefaultAlertResultsXSL;
		}
		text2 = SPUtility.GetLocalizedString(text2, "Microsoft.Office.Server.Search", web.Language);
		value2 = new XslCompiledTransform();
		try
		{
			using XmlReader stylesheet = XmlReader.Create(new StringReader(text2));
			value2.Load(stylesheet, new XsltSettings(), null);
		}
		catch (Exception ex)
		{
			string text3 = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_AlertsXslLoadFailed_Error), new object[1] { ex.Message + ex.StackTrace });
			ULS.SendExceptionTag(1684812898u, ULSCat.msoulscat_SEARCH_Query, ex, text3);
			throw new ArgumentException(text3, ex);
		}
		lock (CompiledTransformationsLock)
		{
			CompiledTransformations[key] = value2;
			return value2;
		}
	}

	public bool PreUpdate(SPAlert a, SPWeb web, bool newAlert, string properties)
	{
		if (newAlert)
		{
			if (!web.Site.WebApplication.AlertsEnabled)
			{
				return true;
			}
			SearchServiceApplicationProxy serviceApplicationProxy = GetServiceApplicationProxy(web.Site);
			if (serviceApplicationProxy == null)
			{
				ULS.SendTraceTag(1718641203u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Search alert: Failed to find an associated search application proxy for web '{0}.", new object[1] { web.Url }));
				throw new SPException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlertsDisabled));
			}
			AlertManagerInfo searchAlertManagerInfo = serviceApplicationProxy.GetSearchAlertManagerInfo();
			if (searchAlertManagerInfo == null)
			{
				ULS.SendTraceTag(1718641204u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Search alert: GetSearchAlertManagerInfo returned NULL from the search application proxy for web '{0}.", new object[1] { web.Url }));
				throw new SPException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlertsDisabled));
			}
			if (!searchAlertManagerInfo.SearchAlertsEnabled)
			{
				ULS.SendTraceTag(1718641205u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Search alert: Search Alerts is disabled at the the search service application level");
				throw new SPException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlertsDisabled));
			}
		}
		if (string.IsNullOrEmpty(a.Properties["UserIdentity"]))
		{
			SPIdentityContext current = SPIdentityContext.Current;
			try
			{
				SPIdentityContextSerializer sPIdentityContextSerializer = new SPIdentityContextSerializer(new UserProfileIdentityClaimsResolver());
				a.Properties["UserIdentity"] = Convert.ToBase64String(sPIdentityContextSerializer.GetBytes(current));
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1718641207u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "Search alert: failed to get User Identity - Exception '{0}'.", ex.Message);
				throw new SPException(newAlert ? Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlertsCreationRequiresUPA) : Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlertsUpdateRequiresUPA));
			}
			a.Properties.Update();
		}
		a.AlertTime = DateTime.Now;
		if (a.AlertFrequency == SPAlertFrequency.Daily)
		{
			a.AlertTime += new TimeSpan(24, 0, 0);
		}
		else
		{
			a.AlertTime += new TimeSpan(168, 0, 0);
		}
		return true;
	}

	public bool PostUpdate(SPAlert a, SPWeb web, bool newAlert, string properties)
	{
		return true;
	}

	private void ProcessAlertUpgrade(SPWeb web, int UserId)
	{
		string key = string.Format("{0}{1}", "UserO14AlertUpgradeInfo_", UserId);
		Microsoft.Office.Server.Search.Query.SearchAlertO14UpgradeHandler searchAlertO14UpgradeHandler = ((!string.IsNullOrEmpty(web.Properties[key])) ? new Microsoft.Office.Server.Search.Query.SearchAlertO14UpgradeHandler(web.Properties[key]) : new Microsoft.Office.Server.Search.Query.SearchAlertO14UpgradeHandler());
		if (searchAlertO14UpgradeHandler.NeedToNotify())
		{
			string text = web.ToString();
			string subject = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchResults_AESearchAlertUpgradeNotificationSubject, web.UICulture), text);
			string strUrl = SPUtility.GetWebLayoutsFolder(web) + "MySubs.aspx";
			strUrl = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.AppendQueryStringParameterToUrl(strUrl, "UpgradeSearchAlerts", "1");
			strUrl = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.AppendQueryStringParameterToUrl(strUrl, "SearchAlerts", "1");
			string arg = $"<a href=\"{SPHttpUtility.UrlPathEncode(web.Url, allowHashParameter: true, encodeUnicodeCharacters: false)}\" title=\"{SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchResults_AESearchAlertUpgradeNotificationBodyMain, web.UICulture))}\">{SPHttpUtility.HtmlEncode(text)}</a>";
			string arg2 = $"<a href=\"{SPHttpUtility.UrlPathEncode(strUrl, allowHashParameter: true, encodeUnicodeCharacters: false)}\" title=\"{SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchResults_AESearchAlertUpgradeNotificationBodyMain, web.UICulture))}\">{SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchResults_AESearchAlertUpgradeNotificationBodyLink, web.UICulture))}</a>";
			string text2 = string.Format(SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchResults_AESearchAlertUpgradeNotificationBodyMain, web.UICulture)), arg, arg2);
			string htmlBody = $"<p style=\"font-family:calibri;color:#4e5453;\">{SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchResults_AESearchAlertUpgradeNotificationBodyWelcome, web.UICulture))}<br/><br/>{text2}<br/><br/>{SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchResults_AESearchAlertUpgradeNotificationBodyContact, web.UICulture))}<br/><br/>{SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchResults_AESearchAlertUpgradeNotificationBodyThanks, web.UICulture))}</p>";
			SPUtility.SendEmail(web, fAppendHtmlTag: false, fHtmlEncode: false, web.SiteUsers.GetByID(UserId).Email, subject, htmlBody);
			searchAlertO14UpgradeHandler.OnNotify();
			web.Properties[key] = searchAlertO14UpgradeHandler.ToString();
			web.Properties.Update();
			web.Update();
		}
	}

	public bool OnNotification(SPAlertHandlerParams alertHandlerParams)
	{
		SPSite sPSite = null;
		try
		{
			SPAlert a = alertHandlerParams.a;
			if (a == null)
			{
				ULS.SendTraceTag(1684812663u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Search alert: The parameter 'alertHandlerParams.a' (the alert object) is 'null'; Skipping.");
				return false;
			}
			try
			{
				sPSite = new SPSite(alertHandlerParams.siteId);
			}
			catch (FileNotFoundException ex)
			{
				string output = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_SearchAlertHandlerFailure_Error), new object[1] { ex.ToString() });
				ULS.SendTraceTag(1684812664u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, output);
				return false;
			}
			int num = 10;
			SearchServiceApplicationProxy searchServiceApplicationProxy = null;
			AlertManagerInfo alertManagerInfo = null;
			try
			{
				searchServiceApplicationProxy = GetServiceApplicationProxy(sPSite);
				if (searchServiceApplicationProxy == null)
				{
					ULS.SendTraceTag(2376711u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "Search alert: Failed to find an associated search application proxy for site '{0}' (alert '{1}'); Skipping.", alertHandlerParams.siteId, a.ID.ToString());
					return false;
				}
				alertManagerInfo = searchServiceApplicationProxy.GetSearchAlertManagerInfo();
				if (alertManagerInfo == null)
				{
					ULS.SendTraceTag(1718641208u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Search alert: GetSearchAlertManagerInfo returned NULL from the search application proxy for site '{0}.", new object[1] { alertHandlerParams.siteId }));
					return false;
				}
				if (!alertManagerInfo.SearchAlertsEnabled)
				{
					ULS.SendTraceTag(1718562915u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Search alert: Disabled at the SSA level.");
					return true;
				}
				num = alertManagerInfo.SearchAlertNotificationQuota;
				ULS.SendTraceTag(1718641209u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Search alert: Current notification quota is {0}.", num.ToString(CultureInfo.InvariantCulture));
			}
			catch (Exception ex2)
			{
				ULS.SendExceptionTag(1684812849u, ULSCat.msoulscat_SEARCH_Query, ex2, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_AccessAlertSettingsFailed_Error));
				return false;
			}
			DateTime alertTime = a.AlertTime;
			TimeSpan timeSpan = ((a.AlertFrequency != SPAlertFrequency.Weekly) ? TimeSpan.FromDays(1.0) : TimeSpan.FromDays(7.0));
			ULS.SendTraceTag(1684812850u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Search Alert:  Site='{0}'; Alert='{1}'; Frequency='{2}'; AlertTime='{3}' (local); Items found/modified after '{4}' (local); Notification quota='{5}'", alertHandlerParams.siteId, a.ID.ToString(), timeSpan.ToString(), alertTime.ToString(), (alertTime - timeSpan).ToString(), num.ToString());
			if (alertTime + timeSpan <= DateTime.Now)
			{
				ULS.SendTraceTag(1684812851u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Search Alert: Skipping Search alert '{0}'; losing notifications on changes between '{1}' (local) and '{2}' (local).", a.ID, (alertTime - timeSpan).ToString(), alertTime.ToString());
				return true;
			}
			using SPWeb sPWeb = sPSite.OpenWeb(alertHandlerParams.webId);
			if (string.IsNullOrEmpty(a.Properties["UserIdentity"]))
			{
				ULS.SendTraceTag(2376712u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Search alert: Alert <{0}> is O14-style alert.", a.ID);
				ProcessAlertUpgrade(sPWeb, a.UserId);
				return true;
			}
			SearchAlert searchAlert = new SearchAlert(sPWeb.Alerts, a);
			XmlDocument xmlDocument = null;
			string value = null;
			using (Query query = searchAlert.CreateSearchQuery(sPSite))
			{
				query.RowLimit = num;
				query.TrimDuplicates = false;
				query.ClientType = QueryLogClientType.Alerts.ToString();
				DateTime dateTime = alertTime - timeSpan;
				query.Properties[SearchAlert.PropBagKey_ChangeType] = (int)searchAlert.ChangeType;
				query.Properties[SearchAlert.PropBagKey_AlertBaselineTime] = dateTime;
				value = query.QueryProperties.QueryText;
				ResultTable resultTable = null;
				SPServiceContext context = SPServiceContext.GetContext(sPSite);
				ResultTableCollection resultTableCollection;
				using (new SPServiceContextScope(context))
				{
					SPIdentityContextSerializer sPIdentityContextSerializer = new SPIdentityContextSerializer(new UserProfileIdentityClaimsResolver());
					SPIdentityContext identityContext = sPIdentityContextSerializer.GetIdentityContext(Convert.FromBase64String(a.Properties["UserIdentity"]));
					using (identityContext.Impersonate())
					{
						SearchExecutor searchExecutor = new SearchExecutor();
						try
						{
							resultTableCollection = searchExecutor.ExecuteQuery(query);
						}
						catch (Exception ex3)
						{
							string output2 = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_ExecuteQueryFailed_Error), new object[1] { ex3.Message });
							ULS.SendExceptionTag(1684812852u, ULSCat.msoulscat_SEARCH_Query, ex3, output2);
							return false;
						}
					}
				}
				resultTable = resultTableCollection.Where((ResultTable t) => t.TableType == KnownTableTypes.RelevantResults).FirstOrDefault();
				ULS.SendTraceTag(1684812853u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Search alert: '{0}' results", resultTable.RowCount.ToString());
				if (resultTable.RowCount == 0)
				{
					return true;
				}
				xmlDocument = new XmlDocument();
				XmlElement xmlElement = xmlDocument.CreateElement("All_Results");
				Microsoft.Office.Server.Search.WebControls.SearchCommon.AppendHitsToXmlDocument(xmlDocument, xmlElement, resultTable, addImageIcon: false, resultTableCollection, query.Culture, SPUtility.GetWebLayoutsFolder(sPWeb) + "images/", dateTime, bAlerts: true, null, isRssQuery: false);
				xmlDocument.AppendChild(xmlElement);
			}
			string text = SPUtility.GetWebLayoutsFolder(sPWeb) + "SubEdit.aspx?Alert=" + searchAlert.InnerAlert.ID;
			string parameter = text;
			string strUrl = SPUtility.GetWebLayoutsFolder(sPWeb) + "MySubs.aspx";
			strUrl = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.AppendQueryStringParameterToUrl(strUrl, "SearchAlerts", "1");
			string additionalNodes = "/results.aspx";
			try
			{
				if (PublishingWeb.GetPagesListId(sPWeb) != Guid.Empty)
				{
					string pagesListName = PublishingWeb.GetPagesListName(sPWeb);
					if (!string.IsNullOrEmpty(pagesListName))
					{
						additionalNodes = SPUrlUtility.CombineUrl(pagesListName, additionalNodes);
					}
				}
			}
			catch (NullReferenceException)
			{
			}
			additionalNodes = SPUrlUtility.CombineUrl(sPWeb.Url, additionalNodes);
			additionalNodes = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.AppendQueryStringParameterToUrl(additionalNodes, "k", value);
			XsltArgumentList xsltArgumentList = new XsltArgumentList();
			xsltArgumentList.AddParam("AlertFrequency", string.Empty, (searchAlert.InnerAlert.AlertFrequency == SPAlertFrequency.Daily) ? Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchResults_AEAlertDaily, sPWeb.UICulture) : string.Empty);
			xsltArgumentList.AddParam("AlertFrequencyText", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo((searchAlert.InnerAlert.AlertFrequency == SPAlertFrequency.Daily) ? Microsoft.Office.Server.Search.LocStringId.SearchResults_AEAlertDaily : Microsoft.Office.Server.Search.LocStringId.SearchResults_AEAlertWeekly, sPWeb.UICulture));
			xsltArgumentList.AddParam("DelAlertLink", string.Empty, text);
			xsltArgumentList.AddParam("DelAlertLinkText", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchResults_AERemoveAlert, sPWeb.UICulture));
			xsltArgumentList.AddParam("EditAlertLink", string.Empty, parameter);
			xsltArgumentList.AddParam("EditAlertLinkText", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchResults_AEEditAlert, sPWeb.UICulture));
			xsltArgumentList.AddParam("MngAlertLink", string.Empty, strUrl);
			xsltArgumentList.AddParam("MngAlertLinkText", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchResults_AEMyAlerts, sPWeb.UICulture));
			xsltArgumentList.AddParam("AlertQuerySearchResultLink", string.Empty, additionalNodes);
			xsltArgumentList.AddParam("AlertQuerySearchResultLinkText", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchResults_AEAlertQuerySearchResults, sPWeb.UICulture));
			xsltArgumentList.AddParam("NewResultsText", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchResults_AENewResults, sPWeb.UICulture));
			xsltArgumentList.AddParam("ChangedResultsText", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchResults_AEChangedResults, sPWeb.UICulture));
			xsltArgumentList.AddParam("CreatedByText", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_PropertyCreatedBy, sPWeb.UICulture));
			xsltArgumentList.AddParam("ModifiedByText", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_PropertyModifiedBy, sPWeb.UICulture));
			xsltArgumentList.AddParam("PageDirection", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.PageDirection, sPWeb.UICulture));
			Microsoft.Office.Server.Search.WebControls.SearchResultsBaseRuntime extension = new Microsoft.Office.Server.Search.WebControls.SearchResultsBaseRuntime();
			xsltArgumentList.AddExtensionObject("http://schemas.microsoft.com/WebParts/v3/searchresults/runtime", extension);
			StringWriter stringWriter = new StringWriter();
			XmlTextWriter results = new XmlTextWriter(stringWriter);
			try
			{
				GetXsltTransform(searchServiceApplicationProxy, alertManagerInfo, sPWeb).Transform(xmlDocument, xsltArgumentList, results, null);
			}
			catch (Exception ex5)
			{
				string text2 = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_AlertsXslTransformFailed_Error), new object[1] { ex5.Message });
				ULS.SendExceptionTag(1684812854u, ULSCat.msoulscat_SEARCH_Query, ex5, text2);
				throw new ArgumentException(text2, ex5);
			}
			ULS.SendTraceTag(1684812855u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Monitorable, "Search alert: Sending e-mail");
			ULS.SendTraceTag(2233760u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Monitorable, stringWriter.ToString());
			SPUtility.SendEmail(sPWeb, fAppendHtmlTag: false, fHtmlEncode: false, sPWeb.SiteUsers.GetByID(a.UserId).Email, string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchResults_AESearchAlertSubject, new CultureInfo((int)sPWeb.Language)), alertHandlerParams.headers["Subject"]), stringWriter.ToString());
		}
		catch (Exception ex6)
		{
			string output3 = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_SearchAlertHandlerFailure_Error), new object[1] { ex6.Message });
			ULS.SendExceptionTag(1684812856u, ULSCat.msoulscat_SEARCH_Query, ex6, output3);
			return false;
		}
		finally
		{
			if (sPSite != null)
			{
				sPSite.Dispose();
				sPSite = null;
			}
		}
		return true;
	}

	internal static void InsertAlertTemplate()
	{
		SPWebService contentService = SPWebService.ContentService;
		SPAlertTemplateCollection sPAlertTemplateCollection = new SPAlertTemplateCollection(contentService);
		SPAlertTemplate value = sPAlertTemplateCollection.GetValue<SPAlertTemplate>(_searchTemplateName);
		if (null == value)
		{
			ULS.SendTraceTag(1684812857u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Creating Search alert template '{0}'.", _searchTemplateName);
			value = sPAlertTemplateCollection.Add();
			value.Name = _searchTemplateName;
			value.Xml = _strSearchTemplateXml;
			value.Update();
		}
		else
		{
			ULS.SendTraceTag(1684812897u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Search alert template '{0}' already exists.", _searchTemplateName);
		}
	}
}
