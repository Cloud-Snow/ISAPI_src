using System;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Net;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using System.Xml.XPath;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[CLSCompliant(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:sharepoint:RSSAggregatorWebPart")]
public class RSSAggregatorWebPart : DataFormWebPart
{
	private const string FeedLimitVariableName = "rss_FeedLimit";

	private const string ExpandFeedVariableName = "rss_ExpandFeed";

	private const string LocaleID = "rss_LCID";

	private const string WebPartID = "rss_WebPartID";

	private const string AlignValue = "rss_alignValue";

	private const string IsDesignMode = "rss_IsDesignMode";

	private const string DefaultXsl = "<xsl:stylesheet xmlns:x=\"http://www.w3.org/2001/XMLSchema\"\r\n               version=\"1.0\" exclude-result-prefixes=\"xsl ddwrt msxsl rssaggwrt\" \r\n               xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\"\r\n               xmlns:rssaggwrt=\"http://schemas.microsoft.com/WebParts/v3/rssagg/runtime\"\r\n               xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\"\r\n               xmlns:rssFeed=\"urn:schemas-microsoft-com:sharepoint:RSSAggregatorWebPart\"\r\n               xmlns:rdf=\"http://www.w3.org/1999/02/22-rdf-syntax-ns#\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\"\r\n               xmlns:rss1=\"http://purl.org/rss/1.0/\" xmlns:atom=\"http://www.w3.org/2005/Atom\"\r\n               xmlns:itunes=\"http://www.itunes.com/dtds/podcast-1.0.dtd\"\r\n               xmlns:atom2=\"http://purl.org/atom/ns#\">\r\n\r\n    <xsl:param name=\"rss_FeedLimit\">5</xsl:param>\r\n    <xsl:param name=\"rss_ExpandFeed\">false</xsl:param>\r\n    <xsl:param name=\"rss_LCID\">1033</xsl:param>\r\n    <xsl:param name=\"rss_WebPartID\">RSS_Viewer_WebPart</xsl:param>\r\n    <xsl:param name=\"rss_alignValue\">left</xsl:param>\r\n    <xsl:param name=\"rss_IsDesignMode\">True</xsl:param>\r\n\r\n        <xsl:template match=\"rss\">\r\n            <xsl:call-template name=\"RSSMainTemplate\"/>\r\n        </xsl:template>\r\n\r\n        <xsl:template match=\"rdf:RDF\">\r\n            <xsl:call-template name=\"RDFMainTemplate\"/>\r\n        </xsl:template>\r\n\r\n        <xsl:template match=\"atom:feed\">\r\n            <xsl:call-template name=\"ATOMMainTemplate\"/>\r\n        </xsl:template>\r\n\r\n        <xsl:template match=\"atom2:feed\">\r\n            <xsl:call-template name=\"ATOM2MainTemplate\"/>\r\n        </xsl:template>\r\n\r\n        <xsl:template name=\"RSSMainTemplate\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:variable name=\"Rows\" select=\"channel/item\"/>\r\n            <xsl:variable name=\"RowCount\" select=\"count($Rows)\"/>\r\n            <div class=\"slm-layout-main\" >            \r\n            <div class=\"groupheader item medium\">\r\n                        <a href=\"{ddwrt:EnsureAllowedProtocol(string(channel/link))}\">\r\n                            <xsl:value-of select=\"channel/title\"/>\r\n                        </a>\r\n            </div>            \r\n            <xsl:call-template name=\"RSSMainTemplate.body\">\r\n                <xsl:with-param name=\"Rows\" select=\"$Rows\"/>\r\n                <xsl:with-param name=\"RowCount\" select=\"count($Rows)\"/>\r\n            </xsl:call-template>\r\n            </div>\r\n        </xsl:template>\r\n\r\n        <xsl:template name=\"RSSMainTemplate.body\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:param name=\"Rows\"/>\r\n            <xsl:param name=\"RowCount\"/>\r\n            <xsl:for-each select=\"$Rows\">\r\n                <xsl:variable name=\"CurPosition\" select=\"position()\" />\r\n                <xsl:variable name=\"RssFeedLink\" select=\"$rss_WebPartID\" />\r\n                <xsl:variable name=\"CurrentElement\" select=\"concat($RssFeedLink,$CurPosition)\" />\r\n                <xsl:if test=\"($CurPosition &lt;= $rss_FeedLimit)\">\r\n                    <div class=\"item link-item\" >\r\n                            <a href=\"{concat(&quot;javascript:ToggleItemDescription('&quot;,$CurrentElement,&quot;')&quot;)}\" >\r\n                                <xsl:value-of select=\"title\"/>\r\n                            </a>\r\n                            <xsl:if test=\"$rss_ExpandFeed = true()\">\r\n                                <xsl:call-template name=\"RSSMainTemplate.description\">\r\n                                    <xsl:with-param name=\"DescriptionStyle\" select=\"string('display:block;')\"/>\r\n                                    <xsl:with-param name=\"CurrentElement\" select=\"$CurrentElement\"/>\r\n                                </xsl:call-template>\r\n                            </xsl:if>\r\n                            <xsl:if test=\"$rss_ExpandFeed = false()\">\r\n                                <xsl:call-template name=\"RSSMainTemplate.description\">\r\n                                    <xsl:with-param name=\"DescriptionStyle\" select=\"string('display:none;')\"/>\r\n                                    <xsl:with-param name=\"CurrentElement\" select=\"$CurrentElement\"/>\r\n                                </xsl:call-template>\r\n                            </xsl:if>\r\n                    </div>                            \r\n                </xsl:if>\r\n            </xsl:for-each>\r\n        </xsl:template>\r\n\r\n\t<xsl:template name=\"RSSMainTemplate.description\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:param name=\"DescriptionStyle\"/>\r\n            <xsl:param name=\"CurrentElement\"/>\r\n\t    <div id=\"{$CurrentElement}\" class=\"description\" align=\"{$rss_alignValue}\" style=\"{$DescriptionStyle} text-align:{$rss_alignValue};\">\r\n                <xsl:choose>\r\n                    <!-- some RSS2.0 contain pubDate tag, some others dc:date -->\r\n                    <xsl:when test=\"string-length(pubDate) &gt; 0\">\r\n                        <xsl:variable name=\"pubDateLength\" select=\"string-length(pubDate) - 3\" />\r\n\t\t        <xsl:value-of select=\"ddwrt:FormatDate(substring(pubDate,0,$pubDateLength),number($rss_LCID),3)\"/>\r\n                    </xsl:when>\r\n                    <xsl:otherwise>\r\n                    \t<xsl:value-of select=\"ddwrt:FormatDate(string(dc:date),number($rss_LCID),3)\"/>\r\n                    </xsl:otherwise>\r\n                </xsl:choose>\r\n\r\n                <xsl:if test=\"string-length(description) &gt; 0\">\r\n                    <xsl:variable name=\"SafeHtml\">\r\n                        <xsl:call-template name=\"GetSafeHtml\">\r\n                            <xsl:with-param name=\"Html\" select=\"description\"/>\r\n                        </xsl:call-template>\r\n                    </xsl:variable>\r\n                     - <xsl:value-of select=\"$SafeHtml\" disable-output-escaping=\"yes\"/>\r\n                </xsl:if>\r\n\t\t    <div class=\"description\">\r\n\t\t        <a href=\"{ddwrt:EnsureAllowedProtocol(string(link))}\">MoreNewsLink_Text</a>\r\n\t        </div>\r\n        </div>\r\n        </xsl:template>\r\n\r\n\r\n        <xsl:template name=\"RDFMainTemplate\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:variable name=\"Rows\" select=\"rss1:item\"/>\r\n            <xsl:variable name=\"RowCount\" select=\"count($Rows)\"/>\r\n            <div class=\"slm-layout-main\" >\r\n            <div class=\"groupheader item medium\">\r\n                <a href=\"{ddwrt:EnsureAllowedProtocol(string(rss1:channel/rss1:link))}\">\r\n                    <xsl:value-of select=\"rss1:channel/rss1:title\"/>\r\n                </a>\r\n            </div>            \r\n            <xsl:call-template name=\"RDFMainTemplate.body\">\r\n                <xsl:with-param name=\"Rows\" select=\"$Rows\"/>\r\n                <xsl:with-param name=\"RowCount\" select=\"count($Rows)\"/>\r\n            </xsl:call-template>\r\n            </div>\r\n        </xsl:template>\r\n\r\n        <xsl:template name=\"RDFMainTemplate.body\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:param name=\"Rows\"/>\r\n            <xsl:param name=\"RowCount\"/>\r\n            <xsl:for-each select=\"$Rows\">\r\n                <xsl:variable name=\"CurPosition\" select=\"position()\" />\r\n                <xsl:variable name=\"RssFeedLink\" select=\"$rss_WebPartID\" />\r\n                <xsl:variable name=\"CurrentElement\" select=\"concat($RssFeedLink,$CurPosition)\" />\r\n                <xsl:if test=\"($CurPosition &lt;= $rss_FeedLimit)\">\r\n                    <div class=\"item link-item\" >\r\n                        <a href=\"{concat(&quot;javascript:ToggleItemDescription('&quot;,$CurrentElement,&quot;')&quot;)}\" >\r\n                            <xsl:value-of select=\"rss1:title\"/>\r\n                        </a>\r\n                        <xsl:if test=\"$rss_ExpandFeed = true()\">\r\n                                <xsl:call-template name=\"RDFMainTemplate.description\">\r\n                                    <xsl:with-param name=\"DescriptionStyle\" select=\"string('display:block;')\"/>\r\n                                    <xsl:with-param name=\"CurrentElement\" select=\"$CurrentElement\"/>\r\n                                </xsl:call-template>\r\n                        </xsl:if>\r\n                        <xsl:if test=\"$rss_ExpandFeed = false()\">\r\n                                <xsl:call-template name=\"RDFMainTemplate.description\">\r\n                                    <xsl:with-param name=\"DescriptionStyle\" select=\"string('display:none;')\"/>\r\n                                    <xsl:with-param name=\"CurrentElement\" select=\"$CurrentElement\"/>\r\n                                </xsl:call-template>\r\n                        </xsl:if>\r\n                    </div>\r\n\t\t</xsl:if>\r\n            </xsl:for-each>\r\n        </xsl:template>\r\n\r\n\t<xsl:template name=\"RDFMainTemplate.description\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:param name=\"DescriptionStyle\"/>\r\n            <xsl:param name=\"CurrentElement\"/>\r\n\t    <div id=\"{$CurrentElement}\" class=\"description\" align=\"{$rss_alignValue}\" style=\"{$DescriptionStyle} text-align:{$rss_alignValue};\">\r\n\t\t    <xsl:value-of select=\"ddwrt:FormatDate(string(dc:date),number($rss_LCID),3)\"/>\r\n                <xsl:if test=\"string-length(rss1:description) &gt; 0\">\r\n                    <xsl:variable name=\"SafeHtml\">\r\n                        <xsl:call-template name=\"GetSafeHtml\">\r\n                            <xsl:with-param name=\"Html\" select=\"rss1:description\"/>\r\n                        </xsl:call-template>\r\n                    </xsl:variable>\r\n                     - <xsl:value-of select=\"$SafeHtml\" disable-output-escaping=\"yes\"/>\r\n                </xsl:if>\r\n\t\t    <div class=\"description\">\r\n\t\t        <a href=\"{ddwrt:EnsureAllowedProtocol(string(rss1:link))}\">MoreNewsLink_Text</a>\r\n\t        </div>\r\n        </div>\r\n        </xsl:template>\r\n\r\n\r\n        <xsl:template name=\"ATOMMainTemplate\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:variable name=\"Rows\" select=\"atom:entry\"/>\r\n            <xsl:variable name=\"RowCount\" select=\"count($Rows)\"/>\r\n            <div class=\"slm-layout-main\" >\r\n            <div class=\"groupheader item medium\">\r\n                <a href=\"{ddwrt:EnsureAllowedProtocol(string(atom:link/@href))}\">\r\n                    <xsl:value-of select=\"atom:title\"/>\r\n                </a>\r\n            </div>            \r\n            <xsl:call-template name=\"ATOMMainTemplate.body\">\r\n                <xsl:with-param name=\"Rows\" select=\"$Rows\"/>\r\n                <xsl:with-param name=\"RowCount\" select=\"count($Rows)\"/>\r\n            </xsl:call-template>\r\n            </div>\r\n        </xsl:template>\r\n\r\n        <xsl:template name=\"ATOMMainTemplate.body\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:param name=\"Rows\"/>\r\n            <xsl:param name=\"RowCount\"/>\r\n            <xsl:for-each select=\"$Rows\">\r\n                <xsl:variable name=\"CurPosition\" select=\"position()\" />\r\n                <xsl:variable name=\"RssFeedLink\" select=\"$rss_WebPartID\" />\r\n                <xsl:variable name=\"CurrentElement\" select=\"concat($RssFeedLink,$CurPosition)\" />\r\n                <xsl:if test=\"($CurPosition &lt;= $rss_FeedLimit)\">\r\n                            <div class=\"item link-item\" >\r\n                                <a href=\"{concat(&quot;javascript:ToggleItemDescription('&quot;,$CurrentElement,&quot;')&quot;)}\" >\r\n                                    <xsl:value-of select=\"atom:title\"/>\r\n                                </a>\r\n                            <xsl:if test=\"$rss_ExpandFeed = true()\">\r\n                                <xsl:call-template name=\"ATOMMainTemplate.description\">\r\n                                    <xsl:with-param name=\"DescriptionStyle\" select=\"string('display:block;')\"/>\r\n                                    <xsl:with-param name=\"CurrentElement\" select=\"$CurrentElement\"/>\r\n                                </xsl:call-template>\r\n                            </xsl:if>\r\n                            <xsl:if test=\"$rss_ExpandFeed = false()\">\r\n                                <xsl:call-template name=\"ATOMMainTemplate.description\">\r\n                                    <xsl:with-param name=\"DescriptionStyle\" select=\"string('display:none;')\"/>\r\n                                    <xsl:with-param name=\"CurrentElement\" select=\"$CurrentElement\"/>\r\n                                </xsl:call-template>\r\n                            </xsl:if>\r\n                            </div>\r\n\t\t</xsl:if>\r\n            </xsl:for-each>\r\n        </xsl:template>\r\n\r\n\t<xsl:template name=\"ATOMMainTemplate.description\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:param name=\"DescriptionStyle\"/>\r\n            <xsl:param name=\"CurrentElement\"/>\r\n\t    <div id=\"{$CurrentElement}\" class=\"description\" align=\"{$rss_alignValue}\" style=\"{$DescriptionStyle} text-align:{$rss_alignValue};\">\r\n\t\t<xsl:value-of select=\"ddwrt:FormatDate(string(atom:updated),number($rss_LCID),3)\"/>\r\n                <xsl:choose>\r\n                    <xsl:when test=\"string-length(atom:summary) &gt; 0\">\r\n                        <xsl:variable name=\"SafeHtml\">\r\n                            <xsl:call-template name=\"GetSafeHtml\">\r\n                                <xsl:with-param name=\"Html\" select=\"atom:summary\"/>\r\n                            </xsl:call-template>\r\n                        </xsl:variable>\r\n                         - <xsl:value-of select=\"$SafeHtml\" disable-output-escaping=\"yes\"/>\r\n                    </xsl:when>\r\n                    <xsl:when test=\"string-length(atom:content) &gt; 0\">\r\n                        <xsl:variable name=\"SafeHtml\">\r\n                            <xsl:call-template name=\"GetSafeHtml\">\r\n                                <xsl:with-param name=\"Html\" select=\"atom:content\"/>\r\n                            </xsl:call-template>\r\n                        </xsl:variable>\r\n                         - <xsl:value-of select=\"$SafeHtml\" disable-output-escaping=\"yes\"/>\r\n                    </xsl:when>\r\n                </xsl:choose>\r\n\t\t    <div class=\"description\">\r\n\t\t        <a href=\"{ddwrt:EnsureAllowedProtocol(string(atom:link/@href))}\">MoreNewsLink_Text</a>\r\n\t        </div>\r\n        </div>\r\n        </xsl:template>\r\n\r\n        <xsl:template name=\"ATOM2MainTemplate\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:variable name=\"Rows\" select=\"atom2:entry\"/>\r\n            <xsl:variable name=\"RowCount\" select=\"count($Rows)\"/>\r\n            <div class=\"slm-layout-main\" >\r\n            <div class=\"groupheader item medium\">                \r\n                <a href=\"{ddwrt:EnsureAllowedProtocol(string(atom2:link/@href))}\">\r\n                    <xsl:value-of select=\"atom2:title\"/>\r\n                </a>\r\n            </div>\r\n            <xsl:call-template name=\"ATOM2MainTemplate.body\">\r\n                <xsl:with-param name=\"Rows\" select=\"$Rows\"/>\r\n                <xsl:with-param name=\"RowCount\" select=\"count($Rows)\"/>\r\n            </xsl:call-template>\r\n            </div>\r\n        </xsl:template>\r\n\r\n        <xsl:template name=\"ATOM2MainTemplate.body\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:param name=\"Rows\"/>\r\n            <xsl:param name=\"RowCount\"/>\r\n            <xsl:for-each select=\"$Rows\">\r\n                <xsl:variable name=\"CurPosition\" select=\"position()\" />\r\n                <xsl:variable name=\"RssFeedLink\" select=\"$rss_WebPartID\" />\r\n                <xsl:variable name=\"CurrentElement\" select=\"concat($RssFeedLink,$CurPosition)\" />\r\n                <xsl:if test=\"($CurPosition &lt;= $rss_FeedLimit)\">\r\n                     <div class=\"item link-item\" >\r\n                                <a href=\"{concat(&quot;javascript:ToggleItemDescription('&quot;,$CurrentElement,&quot;')&quot;)}\" >\r\n                                    <xsl:value-of select=\"atom2:title\"/>\r\n                                </a>\r\n                            <xsl:if test=\"$rss_ExpandFeed = true()\">\r\n                                <xsl:call-template name=\"ATOM2MainTemplate.description\">\r\n                                    <xsl:with-param name=\"DescriptionStyle\" select=\"string('display:block;')\"/>\r\n                                    <xsl:with-param name=\"CurrentElement\" select=\"$CurrentElement\"/>\r\n                                </xsl:call-template>\r\n                            </xsl:if>\r\n                            <xsl:if test=\"$rss_ExpandFeed = false()\">\r\n                                <xsl:call-template name=\"ATOM2MainTemplate.description\">\r\n                                    <xsl:with-param name=\"DescriptionStyle\" select=\"string('display:none;')\"/>\r\n                                    <xsl:with-param name=\"CurrentElement\" select=\"$CurrentElement\"/>\r\n                                </xsl:call-template>\r\n                            </xsl:if>\r\n                    </div>\r\n\t\t</xsl:if>\r\n            </xsl:for-each>\r\n        </xsl:template>\r\n\r\n\t<xsl:template name=\"ATOM2MainTemplate.description\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:param name=\"DescriptionStyle\"/>\r\n            <xsl:param name=\"CurrentElement\"/>\r\n\t    <div id=\"{$CurrentElement}\" class=\"description\" align=\"{$rss_alignValue}\" style=\"{$DescriptionStyle} text-align:{$rss_alignValue};\">\r\n\t\t    <xsl:value-of select=\"ddwrt:FormatDate(string(atom2:updated),number($rss_LCID),3)\"/>\r\n                <xsl:choose>\r\n                    <xsl:when test=\"string-length(atom2:summary) &gt; 0\">\r\n                        <xsl:variable name=\"SafeHtml\">\r\n                            <xsl:call-template name=\"GetSafeHtml\">\r\n                                <xsl:with-param name=\"Html\" select=\"atom2:summary\"/>\r\n                            </xsl:call-template>\r\n                        </xsl:variable>\r\n                         - <xsl:value-of select=\"$SafeHtml\" disable-output-escaping=\"yes\"/>\r\n                    </xsl:when>\r\n                    <xsl:when test=\"string-length(atom2:content) &gt; 0\">\r\n                        <xsl:variable name=\"SafeHtml\">\r\n                            <xsl:call-template name=\"GetSafeHtml\">\r\n                                <xsl:with-param name=\"Html\" select=\"atom2:content\"/>\r\n                            </xsl:call-template>\r\n                        </xsl:variable>\r\n                         - <xsl:value-of select=\"$SafeHtml\" disable-output-escaping=\"yes\"/>\r\n                    </xsl:when>\r\n                </xsl:choose>\r\n\t\t    <div class=\"description\">\r\n    \t\t    <a href=\"{ddwrt:EnsureAllowedProtocol(string(atom2:link/@href))}\">MoreNewsLink_Text</a>\r\n\t        </div>\r\n        </div>\r\n        </xsl:template>\r\n\r\n        <xsl:template name=\"GetSafeHtml\">\r\n            <xsl:param name=\"Html\"/>\r\n            <xsl:choose>\r\n                <xsl:when test=\"$rss_IsDesignMode = 'True'\">\r\n                     <xsl:value-of select=\"$Html\"/>\r\n                </xsl:when>\r\n                <xsl:otherwise>\r\n                     <xsl:value-of select=\"rssaggwrt:MakeSafe($Html)\"/>\r\n                </xsl:otherwise>\r\n            </xsl:choose>\r\n        </xsl:template>\r\n\r\n</xsl:stylesheet>\r\n";

	private string sCallBackFunctionInvocation;

	private bool renderLongRunningUI = true;

	private string rssFeedWPQual;

	private string rssFeedWPDiv;

	private string exceptionMessage = "";

	private string feedUrl = "";

	private int cacheRefreshTime = 120;

	private int feedLimit = 5;

	private bool expandFeed;

	private Collection<NameValuePair> filters = new Collection<NameValuePair>();

	private string m_ConnectedRssUrl = "";

	private string m_rssXmlData = string.Empty;

	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[Resources("RSSWebpart_Property_FeedUrl_Text", "RSSWebpart_ToolPart_Group", "RSSWebpart_Property_FeedUrl_Description")]
	[WebBrowsable(true)]
	public string FeedUrl
	{
		get
		{
			return feedUrl;
		}
		set
		{
			feedUrl = value;
		}
	}

	[DefaultValue(120)]
	[Personalizable(PersonalizationScope.Shared)]
	[Resources("RSSWebpart_Property_CacheRefreshTime_Text", "RSSWebpart_ToolPart_Group", "RSSWebpart_Property_CacheRefreshTime_Text")]
	[WebBrowsable(true)]
	public int CacheRefreshTimeInMins
	{
		get
		{
			return cacheRefreshTime;
		}
		set
		{
			cacheRefreshTime = value;
		}
	}

	[DefaultValue(5)]
	[Personalizable(PersonalizationScope.Shared)]
	[Resources("RSSWebpart_Property_FeedLimit_Text", "RSSWebpart_ToolPart_Group", "RSSWebpart_Property_FeedLimit_Description")]
	[WebBrowsable(true)]
	public int FeedLimit
	{
		get
		{
			return feedLimit;
		}
		set
		{
			feedLimit = ((value > 100) ? 5 : value);
		}
	}

	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[Resources("RSSWebpart_Property_ExpandFeed_Text", "RSSWebpart_ToolPart_Group", "RSSWebpart_Property_ExpandFeed_Description")]
	[WebBrowsable(true)]
	public bool ExpandFeed
	{
		get
		{
			return expandFeed;
		}
		set
		{
			expandFeed = value;
		}
	}

	public override bool AllowXSLTEditing
	{
		get
		{
			if (string.IsNullOrEmpty(FeedUrl) && string.IsNullOrEmpty(m_ConnectedRssUrl))
			{
				return false;
			}
			return true;
		}
	}

	protected override bool ShouldToolPartShowDataSourceID => false;

	protected override bool ShouldToolPartShowParameterBindings => false;

	internal string RSSXmlData
	{
		get
		{
			if (string.IsNullOrEmpty(m_rssXmlData))
			{
				if (!(DataSource is XmlUrlDataSource xmlUrlDataSource))
				{
					return string.Empty;
				}
				SPSite site = SPContext.Current.Site;
				bool flag = true;
				if (site != null)
				{
					flag = site.WebApplication.GetIisSettingsWithFallback(site.Zone).DisableKerberos;
				}
				if (flag)
				{
					xmlUrlDataSource.AuthType = "None";
				}
				else
				{
					xmlUrlDataSource.AuthType = "Negotiate";
				}
				renderLongRunningUI = false;
				EnsureChildControls();
				XPathNavigator xPathNavigator = null;
				try
				{
					xPathNavigator = GetXPathNavigator(string.Empty);
					m_rssXmlData = xPathNavigator.OuterXml;
				}
				catch (Exception)
				{
					m_rssXmlData = string.Empty;
				}
			}
			return m_rssXmlData;
		}
	}

	public RSSAggregatorWebPart()
	{
		base.DataSourceID = "";
		DataSource = null;
		base.UseDefaultStyles = true;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override ToolPart[] GetToolParts()
	{
		ToolPart[] toolParts = base.GetToolParts();
		if (toolParts.Length == 3)
		{
			ToolPart toolPart = toolParts[0];
			toolParts[0] = toolParts[1];
			toolParts[1] = toolParts[2];
			toolParts[2] = toolPart;
			if (toolParts[1] is CustomPropertyToolPart customPropertyToolPart)
			{
				customPropertyToolPart.Expand(0);
			}
		}
		return toolParts;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override bool HandleRuntimeException(Exception ex)
	{
		if (ex is WebException ex2)
		{
			if (ex2.Status.Equals(WebExceptionStatus.ProtocolError))
			{
				HttpStatusCode statusCode = ((HttpWebResponse)ex2.Response).StatusCode;
				switch (statusCode)
				{
				case HttpStatusCode.Unauthorized:
					exceptionMessage = StringResourceManager.GetString(LocStringId.RssWebPart_RuntimeException_Unauthorized);
					break;
				case HttpStatusCode.NotFound:
				case HttpStatusCode.Gone:
					exceptionMessage = StringResourceManager.GetString(LocStringId.RssWebPart_RuntimeException_NotFound);
					break;
				default:
					exceptionMessage = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.RssViewerWebPart_DefaultProtocolError_Message), new object[2]
					{
						statusCode.ToString(),
						((HttpWebResponse)ex2.Response).StatusDescription
					});
					break;
				}
			}
			else
			{
				exceptionMessage = StringResourceManager.GetString(LocStringId.RssWebPart_RuntimeException_Unknown);
			}
		}
		else
		{
			exceptionMessage = StringResourceManager.GetString(LocStringId.TasksAndToolsWebPart_RuntimeException_Message);
		}
		ULS.SendTraceTag(946433384u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.High, "RssWebPart: Exception handed to HandleRuntimeException.HandleException " + ex.ToString());
		return true;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override bool HandleXslException(Exception ex)
	{
		ULS.SendTraceTag(946433385u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.High, "RssWebPart: Exception handed to HandleXslException.HandleException " + ex.ToString());
		exceptionMessage = StringResourceManager.GetString(LocStringId.TasksAndToolsWebPart_XslException_Message);
		return true;
	}

	public override string GetDesignTimeHtml()
	{
		return $"<div><b>{SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.RSSWebpart_Preview_FeedProvider))}</b><br/><ul><li>{SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.RSSWebpart_Preview_Headline1))}</li><li>{SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.RSSWebpart_Preview_Headline2))}</li><li>{SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.RSSWebpart_Preview_Headline3))}</li><li>{SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.RSSWebpart_Preview_Headline4))}</li></ul></div>";
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		if (string.IsNullOrEmpty(Xsl))
		{
			Xsl = "<xsl:stylesheet xmlns:x=\"http://www.w3.org/2001/XMLSchema\"\r\n               version=\"1.0\" exclude-result-prefixes=\"xsl ddwrt msxsl rssaggwrt\" \r\n               xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\"\r\n               xmlns:rssaggwrt=\"http://schemas.microsoft.com/WebParts/v3/rssagg/runtime\"\r\n               xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\"\r\n               xmlns:rssFeed=\"urn:schemas-microsoft-com:sharepoint:RSSAggregatorWebPart\"\r\n               xmlns:rdf=\"http://www.w3.org/1999/02/22-rdf-syntax-ns#\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\"\r\n               xmlns:rss1=\"http://purl.org/rss/1.0/\" xmlns:atom=\"http://www.w3.org/2005/Atom\"\r\n               xmlns:itunes=\"http://www.itunes.com/dtds/podcast-1.0.dtd\"\r\n               xmlns:atom2=\"http://purl.org/atom/ns#\">\r\n\r\n    <xsl:param name=\"rss_FeedLimit\">5</xsl:param>\r\n    <xsl:param name=\"rss_ExpandFeed\">false</xsl:param>\r\n    <xsl:param name=\"rss_LCID\">1033</xsl:param>\r\n    <xsl:param name=\"rss_WebPartID\">RSS_Viewer_WebPart</xsl:param>\r\n    <xsl:param name=\"rss_alignValue\">left</xsl:param>\r\n    <xsl:param name=\"rss_IsDesignMode\">True</xsl:param>\r\n\r\n        <xsl:template match=\"rss\">\r\n            <xsl:call-template name=\"RSSMainTemplate\"/>\r\n        </xsl:template>\r\n\r\n        <xsl:template match=\"rdf:RDF\">\r\n            <xsl:call-template name=\"RDFMainTemplate\"/>\r\n        </xsl:template>\r\n\r\n        <xsl:template match=\"atom:feed\">\r\n            <xsl:call-template name=\"ATOMMainTemplate\"/>\r\n        </xsl:template>\r\n\r\n        <xsl:template match=\"atom2:feed\">\r\n            <xsl:call-template name=\"ATOM2MainTemplate\"/>\r\n        </xsl:template>\r\n\r\n        <xsl:template name=\"RSSMainTemplate\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:variable name=\"Rows\" select=\"channel/item\"/>\r\n            <xsl:variable name=\"RowCount\" select=\"count($Rows)\"/>\r\n            <div class=\"slm-layout-main\" >            \r\n            <div class=\"groupheader item medium\">\r\n                        <a href=\"{ddwrt:EnsureAllowedProtocol(string(channel/link))}\">\r\n                            <xsl:value-of select=\"channel/title\"/>\r\n                        </a>\r\n            </div>            \r\n            <xsl:call-template name=\"RSSMainTemplate.body\">\r\n                <xsl:with-param name=\"Rows\" select=\"$Rows\"/>\r\n                <xsl:with-param name=\"RowCount\" select=\"count($Rows)\"/>\r\n            </xsl:call-template>\r\n            </div>\r\n        </xsl:template>\r\n\r\n        <xsl:template name=\"RSSMainTemplate.body\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:param name=\"Rows\"/>\r\n            <xsl:param name=\"RowCount\"/>\r\n            <xsl:for-each select=\"$Rows\">\r\n                <xsl:variable name=\"CurPosition\" select=\"position()\" />\r\n                <xsl:variable name=\"RssFeedLink\" select=\"$rss_WebPartID\" />\r\n                <xsl:variable name=\"CurrentElement\" select=\"concat($RssFeedLink,$CurPosition)\" />\r\n                <xsl:if test=\"($CurPosition &lt;= $rss_FeedLimit)\">\r\n                    <div class=\"item link-item\" >\r\n                            <a href=\"{concat(&quot;javascript:ToggleItemDescription('&quot;,$CurrentElement,&quot;')&quot;)}\" >\r\n                                <xsl:value-of select=\"title\"/>\r\n                            </a>\r\n                            <xsl:if test=\"$rss_ExpandFeed = true()\">\r\n                                <xsl:call-template name=\"RSSMainTemplate.description\">\r\n                                    <xsl:with-param name=\"DescriptionStyle\" select=\"string('display:block;')\"/>\r\n                                    <xsl:with-param name=\"CurrentElement\" select=\"$CurrentElement\"/>\r\n                                </xsl:call-template>\r\n                            </xsl:if>\r\n                            <xsl:if test=\"$rss_ExpandFeed = false()\">\r\n                                <xsl:call-template name=\"RSSMainTemplate.description\">\r\n                                    <xsl:with-param name=\"DescriptionStyle\" select=\"string('display:none;')\"/>\r\n                                    <xsl:with-param name=\"CurrentElement\" select=\"$CurrentElement\"/>\r\n                                </xsl:call-template>\r\n                            </xsl:if>\r\n                    </div>                            \r\n                </xsl:if>\r\n            </xsl:for-each>\r\n        </xsl:template>\r\n\r\n\t<xsl:template name=\"RSSMainTemplate.description\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:param name=\"DescriptionStyle\"/>\r\n            <xsl:param name=\"CurrentElement\"/>\r\n\t    <div id=\"{$CurrentElement}\" class=\"description\" align=\"{$rss_alignValue}\" style=\"{$DescriptionStyle} text-align:{$rss_alignValue};\">\r\n                <xsl:choose>\r\n                    <!-- some RSS2.0 contain pubDate tag, some others dc:date -->\r\n                    <xsl:when test=\"string-length(pubDate) &gt; 0\">\r\n                        <xsl:variable name=\"pubDateLength\" select=\"string-length(pubDate) - 3\" />\r\n\t\t        <xsl:value-of select=\"ddwrt:FormatDate(substring(pubDate,0,$pubDateLength),number($rss_LCID),3)\"/>\r\n                    </xsl:when>\r\n                    <xsl:otherwise>\r\n                    \t<xsl:value-of select=\"ddwrt:FormatDate(string(dc:date),number($rss_LCID),3)\"/>\r\n                    </xsl:otherwise>\r\n                </xsl:choose>\r\n\r\n                <xsl:if test=\"string-length(description) &gt; 0\">\r\n                    <xsl:variable name=\"SafeHtml\">\r\n                        <xsl:call-template name=\"GetSafeHtml\">\r\n                            <xsl:with-param name=\"Html\" select=\"description\"/>\r\n                        </xsl:call-template>\r\n                    </xsl:variable>\r\n                     - <xsl:value-of select=\"$SafeHtml\" disable-output-escaping=\"yes\"/>\r\n                </xsl:if>\r\n\t\t    <div class=\"description\">\r\n\t\t        <a href=\"{ddwrt:EnsureAllowedProtocol(string(link))}\">MoreNewsLink_Text</a>\r\n\t        </div>\r\n        </div>\r\n        </xsl:template>\r\n\r\n\r\n        <xsl:template name=\"RDFMainTemplate\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:variable name=\"Rows\" select=\"rss1:item\"/>\r\n            <xsl:variable name=\"RowCount\" select=\"count($Rows)\"/>\r\n            <div class=\"slm-layout-main\" >\r\n            <div class=\"groupheader item medium\">\r\n                <a href=\"{ddwrt:EnsureAllowedProtocol(string(rss1:channel/rss1:link))}\">\r\n                    <xsl:value-of select=\"rss1:channel/rss1:title\"/>\r\n                </a>\r\n            </div>            \r\n            <xsl:call-template name=\"RDFMainTemplate.body\">\r\n                <xsl:with-param name=\"Rows\" select=\"$Rows\"/>\r\n                <xsl:with-param name=\"RowCount\" select=\"count($Rows)\"/>\r\n            </xsl:call-template>\r\n            </div>\r\n        </xsl:template>\r\n\r\n        <xsl:template name=\"RDFMainTemplate.body\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:param name=\"Rows\"/>\r\n            <xsl:param name=\"RowCount\"/>\r\n            <xsl:for-each select=\"$Rows\">\r\n                <xsl:variable name=\"CurPosition\" select=\"position()\" />\r\n                <xsl:variable name=\"RssFeedLink\" select=\"$rss_WebPartID\" />\r\n                <xsl:variable name=\"CurrentElement\" select=\"concat($RssFeedLink,$CurPosition)\" />\r\n                <xsl:if test=\"($CurPosition &lt;= $rss_FeedLimit)\">\r\n                    <div class=\"item link-item\" >\r\n                        <a href=\"{concat(&quot;javascript:ToggleItemDescription('&quot;,$CurrentElement,&quot;')&quot;)}\" >\r\n                            <xsl:value-of select=\"rss1:title\"/>\r\n                        </a>\r\n                        <xsl:if test=\"$rss_ExpandFeed = true()\">\r\n                                <xsl:call-template name=\"RDFMainTemplate.description\">\r\n                                    <xsl:with-param name=\"DescriptionStyle\" select=\"string('display:block;')\"/>\r\n                                    <xsl:with-param name=\"CurrentElement\" select=\"$CurrentElement\"/>\r\n                                </xsl:call-template>\r\n                        </xsl:if>\r\n                        <xsl:if test=\"$rss_ExpandFeed = false()\">\r\n                                <xsl:call-template name=\"RDFMainTemplate.description\">\r\n                                    <xsl:with-param name=\"DescriptionStyle\" select=\"string('display:none;')\"/>\r\n                                    <xsl:with-param name=\"CurrentElement\" select=\"$CurrentElement\"/>\r\n                                </xsl:call-template>\r\n                        </xsl:if>\r\n                    </div>\r\n\t\t</xsl:if>\r\n            </xsl:for-each>\r\n        </xsl:template>\r\n\r\n\t<xsl:template name=\"RDFMainTemplate.description\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:param name=\"DescriptionStyle\"/>\r\n            <xsl:param name=\"CurrentElement\"/>\r\n\t    <div id=\"{$CurrentElement}\" class=\"description\" align=\"{$rss_alignValue}\" style=\"{$DescriptionStyle} text-align:{$rss_alignValue};\">\r\n\t\t    <xsl:value-of select=\"ddwrt:FormatDate(string(dc:date),number($rss_LCID),3)\"/>\r\n                <xsl:if test=\"string-length(rss1:description) &gt; 0\">\r\n                    <xsl:variable name=\"SafeHtml\">\r\n                        <xsl:call-template name=\"GetSafeHtml\">\r\n                            <xsl:with-param name=\"Html\" select=\"rss1:description\"/>\r\n                        </xsl:call-template>\r\n                    </xsl:variable>\r\n                     - <xsl:value-of select=\"$SafeHtml\" disable-output-escaping=\"yes\"/>\r\n                </xsl:if>\r\n\t\t    <div class=\"description\">\r\n\t\t        <a href=\"{ddwrt:EnsureAllowedProtocol(string(rss1:link))}\">MoreNewsLink_Text</a>\r\n\t        </div>\r\n        </div>\r\n        </xsl:template>\r\n\r\n\r\n        <xsl:template name=\"ATOMMainTemplate\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:variable name=\"Rows\" select=\"atom:entry\"/>\r\n            <xsl:variable name=\"RowCount\" select=\"count($Rows)\"/>\r\n            <div class=\"slm-layout-main\" >\r\n            <div class=\"groupheader item medium\">\r\n                <a href=\"{ddwrt:EnsureAllowedProtocol(string(atom:link/@href))}\">\r\n                    <xsl:value-of select=\"atom:title\"/>\r\n                </a>\r\n            </div>            \r\n            <xsl:call-template name=\"ATOMMainTemplate.body\">\r\n                <xsl:with-param name=\"Rows\" select=\"$Rows\"/>\r\n                <xsl:with-param name=\"RowCount\" select=\"count($Rows)\"/>\r\n            </xsl:call-template>\r\n            </div>\r\n        </xsl:template>\r\n\r\n        <xsl:template name=\"ATOMMainTemplate.body\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:param name=\"Rows\"/>\r\n            <xsl:param name=\"RowCount\"/>\r\n            <xsl:for-each select=\"$Rows\">\r\n                <xsl:variable name=\"CurPosition\" select=\"position()\" />\r\n                <xsl:variable name=\"RssFeedLink\" select=\"$rss_WebPartID\" />\r\n                <xsl:variable name=\"CurrentElement\" select=\"concat($RssFeedLink,$CurPosition)\" />\r\n                <xsl:if test=\"($CurPosition &lt;= $rss_FeedLimit)\">\r\n                            <div class=\"item link-item\" >\r\n                                <a href=\"{concat(&quot;javascript:ToggleItemDescription('&quot;,$CurrentElement,&quot;')&quot;)}\" >\r\n                                    <xsl:value-of select=\"atom:title\"/>\r\n                                </a>\r\n                            <xsl:if test=\"$rss_ExpandFeed = true()\">\r\n                                <xsl:call-template name=\"ATOMMainTemplate.description\">\r\n                                    <xsl:with-param name=\"DescriptionStyle\" select=\"string('display:block;')\"/>\r\n                                    <xsl:with-param name=\"CurrentElement\" select=\"$CurrentElement\"/>\r\n                                </xsl:call-template>\r\n                            </xsl:if>\r\n                            <xsl:if test=\"$rss_ExpandFeed = false()\">\r\n                                <xsl:call-template name=\"ATOMMainTemplate.description\">\r\n                                    <xsl:with-param name=\"DescriptionStyle\" select=\"string('display:none;')\"/>\r\n                                    <xsl:with-param name=\"CurrentElement\" select=\"$CurrentElement\"/>\r\n                                </xsl:call-template>\r\n                            </xsl:if>\r\n                            </div>\r\n\t\t</xsl:if>\r\n            </xsl:for-each>\r\n        </xsl:template>\r\n\r\n\t<xsl:template name=\"ATOMMainTemplate.description\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:param name=\"DescriptionStyle\"/>\r\n            <xsl:param name=\"CurrentElement\"/>\r\n\t    <div id=\"{$CurrentElement}\" class=\"description\" align=\"{$rss_alignValue}\" style=\"{$DescriptionStyle} text-align:{$rss_alignValue};\">\r\n\t\t<xsl:value-of select=\"ddwrt:FormatDate(string(atom:updated),number($rss_LCID),3)\"/>\r\n                <xsl:choose>\r\n                    <xsl:when test=\"string-length(atom:summary) &gt; 0\">\r\n                        <xsl:variable name=\"SafeHtml\">\r\n                            <xsl:call-template name=\"GetSafeHtml\">\r\n                                <xsl:with-param name=\"Html\" select=\"atom:summary\"/>\r\n                            </xsl:call-template>\r\n                        </xsl:variable>\r\n                         - <xsl:value-of select=\"$SafeHtml\" disable-output-escaping=\"yes\"/>\r\n                    </xsl:when>\r\n                    <xsl:when test=\"string-length(atom:content) &gt; 0\">\r\n                        <xsl:variable name=\"SafeHtml\">\r\n                            <xsl:call-template name=\"GetSafeHtml\">\r\n                                <xsl:with-param name=\"Html\" select=\"atom:content\"/>\r\n                            </xsl:call-template>\r\n                        </xsl:variable>\r\n                         - <xsl:value-of select=\"$SafeHtml\" disable-output-escaping=\"yes\"/>\r\n                    </xsl:when>\r\n                </xsl:choose>\r\n\t\t    <div class=\"description\">\r\n\t\t        <a href=\"{ddwrt:EnsureAllowedProtocol(string(atom:link/@href))}\">MoreNewsLink_Text</a>\r\n\t        </div>\r\n        </div>\r\n        </xsl:template>\r\n\r\n        <xsl:template name=\"ATOM2MainTemplate\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:variable name=\"Rows\" select=\"atom2:entry\"/>\r\n            <xsl:variable name=\"RowCount\" select=\"count($Rows)\"/>\r\n            <div class=\"slm-layout-main\" >\r\n            <div class=\"groupheader item medium\">                \r\n                <a href=\"{ddwrt:EnsureAllowedProtocol(string(atom2:link/@href))}\">\r\n                    <xsl:value-of select=\"atom2:title\"/>\r\n                </a>\r\n            </div>\r\n            <xsl:call-template name=\"ATOM2MainTemplate.body\">\r\n                <xsl:with-param name=\"Rows\" select=\"$Rows\"/>\r\n                <xsl:with-param name=\"RowCount\" select=\"count($Rows)\"/>\r\n            </xsl:call-template>\r\n            </div>\r\n        </xsl:template>\r\n\r\n        <xsl:template name=\"ATOM2MainTemplate.body\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:param name=\"Rows\"/>\r\n            <xsl:param name=\"RowCount\"/>\r\n            <xsl:for-each select=\"$Rows\">\r\n                <xsl:variable name=\"CurPosition\" select=\"position()\" />\r\n                <xsl:variable name=\"RssFeedLink\" select=\"$rss_WebPartID\" />\r\n                <xsl:variable name=\"CurrentElement\" select=\"concat($RssFeedLink,$CurPosition)\" />\r\n                <xsl:if test=\"($CurPosition &lt;= $rss_FeedLimit)\">\r\n                     <div class=\"item link-item\" >\r\n                                <a href=\"{concat(&quot;javascript:ToggleItemDescription('&quot;,$CurrentElement,&quot;')&quot;)}\" >\r\n                                    <xsl:value-of select=\"atom2:title\"/>\r\n                                </a>\r\n                            <xsl:if test=\"$rss_ExpandFeed = true()\">\r\n                                <xsl:call-template name=\"ATOM2MainTemplate.description\">\r\n                                    <xsl:with-param name=\"DescriptionStyle\" select=\"string('display:block;')\"/>\r\n                                    <xsl:with-param name=\"CurrentElement\" select=\"$CurrentElement\"/>\r\n                                </xsl:call-template>\r\n                            </xsl:if>\r\n                            <xsl:if test=\"$rss_ExpandFeed = false()\">\r\n                                <xsl:call-template name=\"ATOM2MainTemplate.description\">\r\n                                    <xsl:with-param name=\"DescriptionStyle\" select=\"string('display:none;')\"/>\r\n                                    <xsl:with-param name=\"CurrentElement\" select=\"$CurrentElement\"/>\r\n                                </xsl:call-template>\r\n                            </xsl:if>\r\n                    </div>\r\n\t\t</xsl:if>\r\n            </xsl:for-each>\r\n        </xsl:template>\r\n\r\n\t<xsl:template name=\"ATOM2MainTemplate.description\" xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" xmlns:msxsl=\"urn:schemas-microsoft-com:xslt\">\r\n            <xsl:param name=\"DescriptionStyle\"/>\r\n            <xsl:param name=\"CurrentElement\"/>\r\n\t    <div id=\"{$CurrentElement}\" class=\"description\" align=\"{$rss_alignValue}\" style=\"{$DescriptionStyle} text-align:{$rss_alignValue};\">\r\n\t\t    <xsl:value-of select=\"ddwrt:FormatDate(string(atom2:updated),number($rss_LCID),3)\"/>\r\n                <xsl:choose>\r\n                    <xsl:when test=\"string-length(atom2:summary) &gt; 0\">\r\n                        <xsl:variable name=\"SafeHtml\">\r\n                            <xsl:call-template name=\"GetSafeHtml\">\r\n                                <xsl:with-param name=\"Html\" select=\"atom2:summary\"/>\r\n                            </xsl:call-template>\r\n                        </xsl:variable>\r\n                         - <xsl:value-of select=\"$SafeHtml\" disable-output-escaping=\"yes\"/>\r\n                    </xsl:when>\r\n                    <xsl:when test=\"string-length(atom2:content) &gt; 0\">\r\n                        <xsl:variable name=\"SafeHtml\">\r\n                            <xsl:call-template name=\"GetSafeHtml\">\r\n                                <xsl:with-param name=\"Html\" select=\"atom2:content\"/>\r\n                            </xsl:call-template>\r\n                        </xsl:variable>\r\n                         - <xsl:value-of select=\"$SafeHtml\" disable-output-escaping=\"yes\"/>\r\n                    </xsl:when>\r\n                </xsl:choose>\r\n\t\t    <div class=\"description\">\r\n    \t\t    <a href=\"{ddwrt:EnsureAllowedProtocol(string(atom2:link/@href))}\">MoreNewsLink_Text</a>\r\n\t        </div>\r\n        </div>\r\n        </xsl:template>\r\n\r\n        <xsl:template name=\"GetSafeHtml\">\r\n            <xsl:param name=\"Html\"/>\r\n            <xsl:choose>\r\n                <xsl:when test=\"$rss_IsDesignMode = 'True'\">\r\n                     <xsl:value-of select=\"$Html\"/>\r\n                </xsl:when>\r\n                <xsl:otherwise>\r\n                     <xsl:value-of select=\"rssaggwrt:MakeSafe($Html)\"/>\r\n                </xsl:otherwise>\r\n            </xsl:choose>\r\n        </xsl:template>\r\n\r\n</xsl:stylesheet>\r\n".Replace("MoreNewsLink_Text", StringResourceManager.GetString(LocStringId.RSSWebpart_MoreNewsLink_Text));
		}
		base.OnInit(e);
		if (base.DataSources.Count == 0 || !(base.DataSources[0] is XmlUrlDataSource))
		{
			DataSource = new XmlUrlDataSource();
		}
		else
		{
			DataSource = (XmlUrlDataSource)base.DataSources[0];
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		rssFeedWPQual = "rssFeedWP_" + ClientID;
		rssFeedWPDiv = "rssFeedWPDiv_" + ClientID;
		base.OnLoad(e);
		if (!PeopleSetup.OnlyBasicFeaturesInstalled())
		{
			CssRegistration.Register("controls.css");
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string LoadResource(string strId)
	{
		string stringByStringId = StringResourceManager.GetStringByStringId(strId);
		if (stringByStringId == null)
		{
			return base.LoadResource(strId);
		}
		return stringByStringId;
	}

	[ConnectionConsumer("Feed Parameter", "IWebPartFieldFeedParameter", AllowsMultipleConnections = true)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void SetConnectionInterfaceForFeedParameter(IWebPartField provider)
	{
		if (provider == null)
		{
			return;
		}
		provider.GetFieldValue(delegate(object fieldValue)
		{
			NameValuePair nameValuePair = new NameValuePair();
			if (provider.Schema != null)
			{
				nameValuePair.Name = provider.Schema.Name;
			}
			if (fieldValue != null)
			{
				nameValuePair.Value = fieldValue.ToString();
			}
			filters.Add(nameValuePair);
		});
	}

	[ConnectionConsumer("Feed URL", "IWebPartFieldFeedUrl", AllowsMultipleConnections = false)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void SetConnectionInterfaceForFeedUrl(IWebPartField provider)
	{
		provider?.GetFieldValue(delegate(object fieldValue)
		{
			if (fieldValue != null)
			{
				m_ConnectedRssUrl = fieldValue.ToString();
			}
		});
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		if (string.IsNullOrEmpty(FeedUrl) && string.IsNullOrEmpty(m_ConnectedRssUrl))
		{
			renderLongRunningUI = false;
			base.DataSourceID = "";
			DataSource = null;
			base.OnPreRender(e);
			return;
		}
		sCallBackFunctionInvocation = Page.ClientScript.GetCallbackEventReference(this, "arg", rssFeedWPQual + "_RssFeedClientCallBack", "'" + rssFeedWPDiv + "'", "OnError", useAsync: true);
		SPPageContentManager.RegisterStartupScript(Page, Page.GetType(), rssFeedWPQual + "_RssFeedClientCallBack", GetScriptForCallBack());
		SPPageContentManager.RegisterStartupScript(Page, Page.GetType(), "OnError", GetScriptForOnError());
		string key = "_RssFeedWebPart_ClientScript";
		if (!SPPageContentManager.IsClientScriptBlockRegistered(Page, key))
		{
			SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), key, GetRssWebPartClientScript());
		}
		if (renderLongRunningUI)
		{
			return;
		}
		try
		{
			XmlUrlDataSource xmlUrlDataSource = ((base.DataSources.Count != 0 && base.DataSources[0] is XmlUrlDataSource) ? ((XmlUrlDataSource)base.DataSources[0]) : new XmlUrlDataSource());
			SPSite site = SPContext.Current.Site;
			bool flag = true;
			if (site != null)
			{
				flag = site.WebApplication.GetIisSettingsWithFallback(site.Zone).DisableKerberos;
			}
			if (flag)
			{
				xmlUrlDataSource.AuthType = "None";
			}
			else
			{
				xmlUrlDataSource.AuthType = "Negotiate";
			}
			xmlUrlDataSource.HttpMethod = "GET";
			xmlUrlDataSource.EnableCaching = true;
			xmlUrlDataSource.CacheDuration = checked(CacheRefreshTimeInMins * 60);
			xmlUrlDataSource.ErrorCacheDuration = 300;
			string text = "";
			text = (string.IsNullOrEmpty(m_ConnectedRssUrl) ? FeedUrl : m_ConnectedRssUrl);
			if (filters != null)
			{
				foreach (NameValuePair filter in filters)
				{
					StringBuilder stringBuilder = new StringBuilder(text);
					if (!text.Contains("?"))
					{
						stringBuilder.Append("?");
					}
					else
					{
						stringBuilder.Append("&");
					}
					stringBuilder.Append(filter.Name);
					stringBuilder.Append("=");
					stringBuilder.Append(filter.Value);
					text = stringBuilder.ToString();
				}
			}
			if (text.StartsWith("/", StringComparison.OrdinalIgnoreCase))
			{
				SPSite contextSite = SPControl.GetContextSite(HttpContext.Current);
				if (contextSite != null)
				{
					text = StringUtils.ConcatUrls(contextSite.Url, text);
				}
			}
			FeedUrl = text;
			DataSource = xmlUrlDataSource;
			ForceTransformRerun();
			base.OnPreRender(e);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(946433386u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Unexpected, "Exception in RssAggregatorWebPart::OnPreRender... {0}", ex);
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderWebPart(HtmlTextWriter output)
	{
		bool flag = true;
		try
		{
			LiteralControl literalControl = new LiteralControl("<table border=\"0\" cellpadding=\"0\" cellspacing=\"0\" width=\"100%\">");
			literalControl.RenderControl(output);
			LiteralControl literalControl2 = new LiteralControl("<tr>");
			literalControl2.RenderControl(output);
			LiteralControl literalControl3 = new LiteralControl("<td>");
			literalControl3.RenderControl(output);
			if (!string.IsNullOrEmpty(exceptionMessage))
			{
				LiteralControl literalControl4 = new LiteralControl(exceptionMessage);
				literalControl4.RenderControl(output);
			}
			else if (renderLongRunningUI && !base.DesignMode)
			{
				LiteralControl literalControl5 = new LiteralControl("<div id=\"" + rssFeedWPDiv + "\" style=\"padding-top:5px;\">");
				literalControl5.RenderControl(output);
				string text = "<center><img src='" + ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "CRPERSPC.GIF") + "' alt='" + StringResourceManager.GetString(LocStringId.KpiListWebPart_LongRunningOp_IconAlt_Text) + "' style='border-width:0px;' /></center>";
				LiteralControl literalControl6 = new LiteralControl(text + "</div>");
				literalControl6.RenderControl(output);
				flag = false;
			}
			else if (string.IsNullOrEmpty(FeedUrl) && string.IsNullOrEmpty(m_ConnectedRssUrl))
			{
				LiteralControl literalControl7 = new LiteralControl("<div align=\"" + SiteInfo.GetLeftAlignValue() + "\" id=\"" + rssFeedWPDiv + "\">");
				literalControl7.RenderControl(output);
				string text2 = "";
				SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
				if (contextWeb.DoesUserHavePermissions(SPBasePermissions.AddAndCustomizePages))
				{
					string text3 = "<a id=\"RssViewerWebpart_OpenToolPaneLink\" href=\"";
					text3 += ToolPane.GetShowToolPaneEvent(this, WebPartManager.EditDisplayMode);
					text3 += "\">";
					text3 += StringResourceManager.GetString(LocStringId.RssViewerWebPart_OpenToolPane_Text);
					text3 += "</a>";
					text2 = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.RssViewerWebPart_FeedUrlNotSet_Text), new object[1] { text3 });
				}
				else
				{
					text2 = StringResourceManager.GetString(LocStringId.RssViewWebPart_FeedUrlNotSet_Readers);
				}
				LiteralControl literalControl8 = new LiteralControl(text2 + "</div>");
				literalControl8.RenderControl(output);
				flag = false;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(946433387u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.High, "Exception in RssAggregatorWebPart::RenderWebPart: {0}", ex);
		}
		finally
		{
			if (flag)
			{
				base.RenderWebPart(output);
			}
			LiteralControl literalControl9 = new LiteralControl("</td>");
			literalControl9.RenderControl(output);
			LiteralControl literalControl10 = new LiteralControl("</tr>");
			literalControl10.RenderControl(output);
			LiteralControl literalControl11 = new LiteralControl("</table>");
			literalControl11.RenderControl(output);
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (string.IsNullOrEmpty(FeedUrl) && string.IsNullOrEmpty(m_ConnectedRssUrl))
		{
			base.DataSourceID = "";
			DataSource = null;
		}
		else if (!renderLongRunningUI)
		{
			base.CreateChildControls();
		}
	}

	protected override bool ConnectToDataSourceControl()
	{
		if (!string.IsNullOrEmpty(FeedUrl) || !string.IsNullOrEmpty(m_ConnectedRssUrl))
		{
			return base.ConnectToDataSourceControl();
		}
		return false;
	}

	protected override void ModifyXsltArgumentList(ArgumentClassWrapper argList)
	{
		argList.SetParameter("rss_FeedLimit", string.Empty, FeedLimit);
		argList.SetParameter("rss_ExpandFeed", string.Empty, ExpandFeed);
		argList.SetParameter("rss_LCID", string.Empty, CultureInfo.CurrentCulture.LCID);
		argList.SetParameter("rss_WebPartID", string.Empty, ID);
		argList.SetParameter("rss_alignValue", string.Empty, SiteInfo.GetLeftAlignValue());
		argList.SetParameter("rss_IsDesignMode", string.Empty, base.DesignMode ? "True" : "False");
		RSSAggregatorTransformRuntime value = new RSSAggregatorTransformRuntime();
		argList.AddExtensionObject("http://schemas.microsoft.com/WebParts/v3/rssagg/runtime", value);
		base.ModifyXsltArgumentList(argList);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string GetCallbackResult()
	{
		string callbackResult = base.GetCallbackResult();
		if (string.IsNullOrEmpty(callbackResult))
		{
			return InvokeCallbackEvent(eventArgument);
		}
		return callbackResult;
	}

	protected string InvokeCallbackEvent(string eventArgument)
	{
		StringWriter stringWriter = new StringWriter(CultureInfo.CurrentCulture);
		HtmlTextWriter writer = new HtmlTextWriter(stringWriter);
		renderLongRunningUI = false;
		OnPreRender(null);
		EnsureChildControls();
		RenderControl(writer);
		return stringWriter.ToString();
	}

	private string GetScriptForCallBack()
	{
		return "                 \r\n                        function " + rssFeedWPQual + "_pageReady()\r\n                        {\r\n                             var arg=''; \r\n                             var context='';\r\n                             if(document.getElementById('" + rssFeedWPDiv + "') != null)\r\n                             {\r\n                                 " + sCallBackFunctionInvocation + ";\r\n                             }\r\n                        \r\n                        }                             \r\n\r\n                        function " + rssFeedWPQual + "_RssFeedClientCallBack(htmlToRender, context) \r\n                        {\r\n                            var displayDiv = document.getElementById('" + rssFeedWPDiv + "');\r\n                            if(displayDiv != null)\r\n                            {\r\n                                displayDiv.innerHTML=htmlToRender;\r\n                            }\r\n                        }                        \r\n\r\n                        " + rssFeedWPQual + "_pageReady();";
	}

	private static string GetScriptForOnError()
	{
		string scriptLiteralToEncode = StringResourceManager.GetString(LocStringId.Webpart_UnexpectedError_Text);
		return "\r\n                function OnError(message, context) \r\n                {\r\n                    var webpartDiv = document.getElementById(context);\r\n                    webpartDiv.innerHTML = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "'; \r\n                }";
	}

	private static string GetRssWebPartClientScript()
	{
		return "\r\n\r\n                                    function ToggleDescription(currentDiv)\r\n                                    {\r\n                                        if(currentDiv.style.display == 'none')\r\n                                        {\r\n                                            currentDiv.style.display = 'block';\r\n                                        }\r\n                                        else\r\n                                        {\r\n                                            currentDiv.style.display = 'none';\r\n                                        }\r\n                                    }\r\n\r\n                                    function ToggleItemDescription(currentDiv) \r\n                                    {\r\n                                        ToggleDescription(document.getElementById(currentDiv));\r\n                                    }\r\n\r\n                                  ";
	}

	internal void EnsureRSSData()
	{
		base.AddDataSourceControls();
		DataBind();
	}
}
