using System;
using System.Collections.Specialized;
using System.IO;
using System.Text.RegularExpressions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Social;

internal class SharepointPreviewer : Microsoft.Office.Server.Social.ISocialLinkPreviewGenerator
{
	private const string qpId = "ID";

	private const string qpList = "List";

	private const string qpSourceDoc = "sourcedoc";

	private static Regex videoPlayerPageRegex = new Regex("http[s]?://.*/.*/forms/.*/videoplayerpage.aspx\\?", RegexOptions.IgnoreCase | RegexOptions.Compiled);

	private static Regex wopiViewerPageRegex = new Regex("http[s]?://.*/_layouts/15/WopiFrame.aspx\\?", RegexOptions.IgnoreCase | RegexOptions.Compiled);

	bool Microsoft.Office.Server.Social.ISocialLinkPreviewGenerator.CanHandleUrl(Uri url)
	{
		return true;
	}

	private static SPSocialAttachment getPreviewFromDocument(SPListItem item)
	{
		SPSocialAttachment sPSocialAttachment = new SPSocialAttachment();
		sPSocialAttachment.AttachmentKind = SPSocialAttachmentKind.Document;
		sPSocialAttachment.Name = item.Name;
		string text = "/" + SPUtility.ContextLayoutsFolder + "/images/";
		sPSocialAttachment.PreviewUri = new Uri(item.Web.Site.MakeFullUrl(text + Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.GetIconName(item.Web, item.Name, item.ProgId, IconSize.Size32)));
		Uri uri = MBUtilities.StringToUri(item.GetWOPIFrameUrl(SPWOPIFrameAction.InteractivePreview));
		if (uri != null)
		{
			sPSocialAttachment.ClickAction = new SPSocialAttachmentAction();
			sPSocialAttachment.ClickAction.ActionKind = SPSocialAttachmentActionKind.AdHocAction;
			sPSocialAttachment.ClickAction.ActionUri = uri;
		}
		sPSocialAttachment.ContentUri = new Uri(item.Web.Site.MakeFullUrl(item.File.ServerRelativeUrl));
		sPSocialAttachment.Uri = MBUtilities.StringToUri(item.GetWOPIFrameUrl(SPWOPIFrameAction.View));
		if (sPSocialAttachment.Uri == null)
		{
			sPSocialAttachment.Uri = sPSocialAttachment.ContentUri;
		}
		return sPSocialAttachment;
	}

	internal static bool GetIntFieldValueIfContains(SPListItem item, Guid fieldId, out int fieldValue)
	{
		bool result = false;
		fieldValue = 0;
		if (item != null && fieldId != Guid.Empty && item.Fields.Contains(fieldId))
		{
			object obj = item[fieldId];
			if (obj != null)
			{
				fieldValue = (int)obj;
				result = true;
			}
		}
		return result;
	}

	private static SPSocialAttachment getPreviewFromVideo(SPListItem item)
	{
		if (item.Fields.ContainsField("VideoSetEmbedCode") && item["VideoSetEmbedCode"] != null)
		{
			return null;
		}
		SPSocialAttachment sPSocialAttachment = new SPSocialAttachment();
		sPSocialAttachment.AttachmentKind = SPSocialAttachmentKind.Video;
		sPSocialAttachment.Name = item.Title;
		if (item.Fields.ContainsField("VideoSetDescription"))
		{
			sPSocialAttachment.Description = item["VideoSetDescription"] as string;
		}
		string text = item[SPBuiltInFieldId.AlternateThumbnailUrl] as string;
		checked
		{
			if (!string.IsNullOrEmpty(text))
			{
				SPFieldUrlValue sPFieldUrlValue = new SPFieldUrlValue(text);
				sPSocialAttachment.PreviewUri = new Uri(sPFieldUrlValue.Url + "?width=120&height=90&xdomain=true");
				int fieldValue = 0;
				if (GetIntFieldValueIfContains(item, FieldIds.VideoWidth, out fieldValue))
				{
					sPSocialAttachment.Width = (uint)fieldValue;
				}
				if (GetIntFieldValueIfContains(item, FieldIds.VideoHeight, out fieldValue))
				{
					sPSocialAttachment.Height = (uint)fieldValue;
				}
			}
			int fieldValue2 = 0;
			if (GetIntFieldValueIfContains(item, FieldIds.VideoLength, out fieldValue2))
			{
				sPSocialAttachment.Length = (uint)fieldValue2;
			}
			sPSocialAttachment.ContentUri = VideoUtility.GetDefaultRendition(item);
			sPSocialAttachment.Uri = new Uri(item.Web.Site.MakeFullUrl(SPUtility.ConcatUrls(item.Web.ServerRelativeUrl, item.Url)));
			sPSocialAttachment.ClickAction = new SPSocialAttachmentAction();
			sPSocialAttachment.ClickAction.ActionKind = SPSocialAttachmentActionKind.AdHocAction;
			sPSocialAttachment.ClickAction.ActionUri = new Uri(item.Web.Site.MakeFullUrl(VideoUtility.GetVideoEmbedSource(item)));
			return sPSocialAttachment;
		}
	}

	SPSocialAttachment Microsoft.Office.Server.Social.ISocialLinkPreviewGenerator.TryGeneratePreview(Uri url, out bool tryOtherPreviewers)
	{
		SPSocialAttachment result = null;
		tryOtherPreviewers = true;
		try
		{
			using SPSite sPSite = new SPSite(url.AbsoluteUri);
			tryOtherPreviewers = false;
			if (sPSite != null)
			{
				using SPWeb sPWeb = sPSite.OpenWeb();
				SPListItem sPListItem = null;
				try
				{
					sPListItem = sPWeb.GetListItem(url.AbsoluteUri);
				}
				catch (FileNotFoundException)
				{
				}
				catch (SPException ex2)
				{
					ULS.SendTraceTag(2393634u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "exception when trying to create item from url {0}, Exception: {1}", url.AbsoluteUri, ex2.ToString());
				}
				if (sPListItem != null)
				{
					result = ((string.IsNullOrEmpty(sPListItem.ProgId) || !VideoUtility.IsVideoSet(sPListItem.ProgId)) ? getPreviewFromDocument(sPListItem) : getPreviewFromVideo(sPListItem));
				}
				else
				{
					Match match = videoPlayerPageRegex.Match(url.OriginalString);
					if (match.Success)
					{
						NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(url.Query);
						int result2 = 0;
						if (!string.IsNullOrEmpty(nameValueCollection["ID"]) && !string.IsNullOrEmpty(nameValueCollection["List"]) && int.TryParse(nameValueCollection["ID"], out result2))
						{
							Guid result3 = Guid.Empty;
							if (Guid.TryParse(nameValueCollection["List"], out result3))
							{
								SPList sPList = sPWeb.Lists[result3];
								sPListItem = sPList.GetItemById(result2);
								if (sPListItem != null)
								{
									result = getPreviewFromVideo(sPListItem);
								}
							}
						}
					}
					else
					{
						match = wopiViewerPageRegex.Match(url.OriginalString);
						if (match.Success)
						{
							NameValueCollection nameValueCollection2 = HttpUtility.ParseQueryString(url.Query);
							if (!string.IsNullOrEmpty(nameValueCollection2["sourcedoc"]))
							{
								using SPWeb sPWeb2 = sPSite.OpenWeb(nameValueCollection2["sourcedoc"]);
								sPListItem = sPWeb2.GetListItem(nameValueCollection2["sourcedoc"]);
								if (sPListItem != null)
								{
									result = getPreviewFromDocument(sPListItem);
								}
							}
						}
					}
				}
			}
		}
		catch (SPException ex3)
		{
			ULS.SendTraceTag(2393635u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "sharepoint exception when trying to create preview from url {0}, Exception: {1}", url.AbsoluteUri, ex3.ToString());
		}
		catch (FileNotFoundException ex4)
		{
			ULS.SendTraceTag(2393664u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "file not found exception when trying to create preview from url {0}, Exception: {1}", url.AbsoluteUri, ex4.ToString());
		}
		return result;
	}
}
