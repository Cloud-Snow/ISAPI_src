using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Connector;
using Microsoft.Office.Server.Search.Internal.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a content source for Microsoft Exchange Server public folder content.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class ExchangePublicFolderContentSource : HierarchicalContentSource
{
	private static string exchange14Scheme = "exchange";

	private static string[] exchangeProtocols = new string[3] { "http", "https", exchange14Scheme };

	public override ContentSourceType Type => ContentSourceType.Exchange;

	internal ExchangePublicFolderContentSource(ContentSourceCollection parent, string name)
		: base(parent, name)
	{
		base.AllowedProtocols = exchangeProtocols;
		base.FollowDirectories = true;
	}

	internal ExchangePublicFolderContentSource(ContentSourceCollection parent, Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal settings)
		: base(parent, settings.name)
	{
		RestoreState(settings);
		base.AllowedProtocols = exchangeProtocols;
	}

	internal new void RestoreState(Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal settings)
	{
		base.RestoreState(settings);
		base.FollowDirectories = settings.pageDepth != 1;
	}

	public override void Update()
	{
		base.Parent.Parent.SearchApplication.SearchApi.EditContentSource(base.Id, base.Name, base.Tag, 0, (!base.FollowDirectories) ? 1 : int.MaxValue, followDirectories: true, base.StartAddresses.GetStartSeeds(), (base.FullCrawlSchedule == null) ? null : base.FullCrawlSchedule.GetTriggerBytes(), (base.IncrementalCrawlSchedule == null) ? null : base.IncrementalCrawlSchedule.GetTriggerBytes(), (int)base.CrawlPriority);
	}

	public static string ConstructExchangeStartAddress(string startAddress)
	{
		string text = startAddress;
		Uri uri = new Uri(text);
		string[] segments = uri.Segments;
		bool flag = false;
		string[] array = segments;
		foreach (string text2 in array)
		{
			if (text2.Contains("owa"))
			{
				flag = true;
				break;
			}
		}
		if (flag)
		{
			Microsoft.Office.Server.Search.Connector.UriParser uriParser = new Microsoft.Office.Server.Search.Connector.UriParser(uri, decodeQueryStringParameters: false);
			uriParser.QueryStringParameters.Add("s_p", uriParser.Scheme);
			uriParser.Scheme = exchange14Scheme;
			text = uriParser.ToUri(encodeCase: true, encodeQueryStringParameters: true).OriginalString;
		}
		return text;
	}

	internal static string GetOriginalExchangeStartAddress(Uri startAddress)
	{
		if (!exchange14Scheme.Equals(startAddress.Scheme, StringComparison.OrdinalIgnoreCase))
		{
			return startAddress.OriginalString;
		}
		Microsoft.Office.Server.Search.Connector.UriParser uriParser = new Microsoft.Office.Server.Search.Connector.UriParser(startAddress, decodeQueryStringParameters: true);
		string text = uriParser.QueryStringParameters.Get("s_p");
		if (!string.IsNullOrEmpty(text))
		{
			uriParser.Scheme = text;
		}
		else
		{
			ULS.SendTraceTag(1718564460u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The exchange start address url " + startAddress.OriginalString + " does not have a scheme query string parameter");
		}
		uriParser.QueryStringParameters.Remove("s_p");
		return uriParser.ToUri(encodeCase: false).OriginalString;
	}
}
