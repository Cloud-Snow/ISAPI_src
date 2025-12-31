using System;
using System.Globalization;
using System.IO;
using System.Net;
using System.Text.RegularExpressions;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Social;

internal class YoutubePreviewGenerator : Microsoft.Office.Server.Social.ISocialLinkPreviewGenerator
{
	private static string[] youtubeHostNames = new string[2] { "youtu.be", "youtube.com" };

	private static Regex videoIdFromShortUrl = new Regex("youtu(?:\\.be|be\\.com)/(?:.*v(?:/|=)|(?:.*/)?)([a-zA-Z0-9-_]+)", RegexOptions.IgnoreCase | RegexOptions.Compiled);

	private static string UrlAttribute = "url";

	private static bool IsYoutubeDomain(Uri url)
	{
		string[] array = youtubeHostNames;
		foreach (string value in array)
		{
			if (url.Host.EndsWith(value, StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
		}
		return false;
	}

	private static string extractVideoId(Uri url)
	{
		Match match = videoIdFromShortUrl.Match(url.OriginalString);
		string result = string.Empty;
		if (match.Groups.Count >= 2)
		{
			result = match.Groups[1].Value;
		}
		return result;
	}

	private static Stream getYoutubeData(string videoId)
	{
		string requestUriString = string.Format(CultureInfo.InvariantCulture, "https://gdata.youtube.com/feeds/api/videos/{0}?v=2", new object[1] { videoId });
		HttpWebRequest httpWebRequest = (HttpWebRequest)WebRequest.Create(requestUriString);
		if (httpWebRequest == null)
		{
			return null;
		}
		httpWebRequest.AutomaticDecompression = DecompressionMethods.None;
		httpWebRequest.AllowAutoRedirect = false;
		try
		{
			HttpWebResponse httpWebResponse = (HttpWebResponse)httpWebRequest.GetResponse();
			return httpWebResponse.GetResponseStream();
		}
		catch (WebException ex)
		{
			ULS.SendTraceTag(2393629u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "call to youtube failed, Exception: {0}", ex.ToString());
			if (ex.Response != null)
			{
				using WebResponse webResponse = ex.Response;
				HttpWebResponse httpWebResponse2 = (HttpWebResponse)webResponse;
				ULS.SendTraceTag(2393630u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "youtube response status code: {0}", httpWebResponse2.StatusCode);
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2393631u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "getYoutubeData crashed, Exception: {0}", ex2.ToString());
			throw;
		}
		return null;
	}

	private static uint GetUintAttributeIfExists(XmlNode node, string attributeName)
	{
		uint result = 0u;
		if (node.Attributes[attributeName] != null && !uint.TryParse(node.Attributes[attributeName].Value, out result))
		{
			result = 0u;
		}
		return result;
	}

	private static SPSocialAttachment getPreviewFromResponseData(Stream response, string videoId)
	{
		SPSocialAttachment sPSocialAttachment = new SPSocialAttachment();
		sPSocialAttachment.AttachmentKind = SPSocialAttachmentKind.Video;
		try
		{
			XmlDocument xmlDocument = new XmlDocument();
			using (XmlTextReader xmlTextReader = new XmlTextReader(response))
			{
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument.Load(xmlTextReader);
				XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(xmlDocument.NameTable);
				xmlNamespaceManager.AddNamespace("a", "http://www.w3.org/2005/Atom");
				xmlNamespaceManager.AddNamespace("media", "http://search.yahoo.com/mrss/");
				xmlNamespaceManager.AddNamespace("app", "http://www.w3.org/2007/app");
				xmlNamespaceManager.AddNamespace("gd", "http://schemas.google.com/g/2005");
				xmlNamespaceManager.AddNamespace("yt", "http://gdata.youtube.com/schemas/2007");
				XmlNode documentElement = xmlDocument.DocumentElement;
				if (documentElement != null)
				{
					XmlNode xmlNode = documentElement.SelectSingleNode("a:title", xmlNamespaceManager);
					if (xmlNode != null)
					{
						sPSocialAttachment.Name = xmlNode.InnerText;
					}
					XmlNode xmlNode2 = documentElement.SelectSingleNode("media:group/media:description", xmlNamespaceManager);
					if (xmlNode2 != null)
					{
						sPSocialAttachment.Description = xmlNode2.InnerText;
					}
					XmlNode xmlNode3 = documentElement.SelectSingleNode("media:group/media:player", xmlNamespaceManager);
					if (xmlNode3 != null && xmlNode3.Attributes[UrlAttribute] != null)
					{
						sPSocialAttachment.ContentUri = new Uri(xmlNode3.Attributes[UrlAttribute].Value);
						sPSocialAttachment.Uri = sPSocialAttachment.ContentUri;
					}
					XmlNode xmlNode4 = documentElement.SelectSingleNode("media:group/yt:duration", xmlNamespaceManager);
					if (xmlNode4 != null)
					{
						sPSocialAttachment.Length = GetUintAttributeIfExists(xmlNode4, "seconds");
					}
					sPSocialAttachment.ClickAction = new SPSocialAttachmentAction();
					sPSocialAttachment.AttachmentKind = SPSocialAttachmentKind.Video;
					XmlNode xmlNode5 = documentElement.SelectSingleNode("yt:accessControl[@action=\"embed\"]", xmlNamespaceManager);
					if (xmlNode5 != null && xmlNode5.Attributes["permission"] != null && string.Compare(xmlNode5.Attributes["permission"].Value, "allowed", StringComparison.OrdinalIgnoreCase) != 0)
					{
						sPSocialAttachment.ClickAction.ActionKind = SPSocialAttachmentActionKind.Navigate;
						sPSocialAttachment.ClickAction.ActionUri = sPSocialAttachment.ContentUri;
					}
					else
					{
						sPSocialAttachment.ClickAction.ActionKind = SPSocialAttachmentActionKind.AdHocAction;
						string uriString = string.Format(CultureInfo.InvariantCulture, "https://www.youtube.com/embed/{0}?enablejsapi=1&autoplay=1", new object[1] { videoId });
						sPSocialAttachment.ClickAction.ActionUri = new Uri(uriString);
					}
					XmlNode xmlNode6 = documentElement.SelectSingleNode("media:group/media:thumbnail[@yt:name=\"default\"]", xmlNamespaceManager);
					if (xmlNode6 != null && xmlNode6.Attributes[UrlAttribute] != null)
					{
						sPSocialAttachment.PreviewUri = new Uri(xmlNode6.Attributes[UrlAttribute].Value);
						sPSocialAttachment.Width = GetUintAttributeIfExists(xmlNode6, "width");
						sPSocialAttachment.Height = GetUintAttributeIfExists(xmlNode6, "height");
					}
				}
			}
			return sPSocialAttachment;
		}
		catch (XmlException ex)
		{
			ULS.SendTraceTag(2393632u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "YoutubePreivewGenerator.getPreviewFromResponseData failed with XML Exception - did the Youtube schema change ? Exception: {0}", ex.ToString());
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2393633u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "getPreviewFromResponseData crashed, Exception: {0}", ex2.ToString());
			throw;
		}
		return null;
	}

	bool Microsoft.Office.Server.Social.ISocialLinkPreviewGenerator.CanHandleUrl(Uri url)
	{
		return IsYoutubeDomain(url);
	}

	SPSocialAttachment Microsoft.Office.Server.Social.ISocialLinkPreviewGenerator.TryGeneratePreview(Uri url, out bool tryOtherPreviewers)
	{
		SPSocialAttachment result = null;
		if (IsYoutubeDomain(url))
		{
			string text = extractVideoId(url);
			if (!string.IsNullOrEmpty(text))
			{
				Stream youtubeData = getYoutubeData(text);
				if (youtubeData != null)
				{
					result = getPreviewFromResponseData(youtubeData, text);
				}
			}
			tryOtherPreviewers = false;
		}
		else
		{
			tryOtherPreviewers = true;
		}
		return result;
	}
}
