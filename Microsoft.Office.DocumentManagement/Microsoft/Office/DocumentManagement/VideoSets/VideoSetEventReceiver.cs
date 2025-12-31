using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.DocumentManagement.VideoSets;

internal class VideoSetEventReceiver : SPItemEventReceiver
{
	internal static readonly string ReceiverName = typeof(VideoSetEventReceiver).Name;

	internal static readonly int SequenceNumber = 2500;

	internal static readonly int MaxTryNumber = 100;

	internal static string VideoSetEventReceiverIsVideoFileMonitoredScope = "VideoSetEventReceiverIsVideoFileMonitoredScope";

	internal static string VideoSetEventReceiverGrowUpMonitoredScope = "VideoSetEventReceiverGrowUpMonitoredScope";

	public override void ItemAdded(SPItemEventProperties properties)
	{
		HandleItemChangeEvent(properties);
	}

	public override void ItemUpdated(SPItemEventProperties properties)
	{
		if (IsLargeFileFixEnabled())
		{
			HandleItemChangeEvent(properties);
		}
	}

	private static void HandleItemChangeEvent(SPItemEventProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		using (EventReceiverUtility.GetDisabledEventFiringScope())
		{
			ULS.SendTraceTag(8778443u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "VideoSet EventReceiver: start.");
			string fileName;
			string videoSetName;
			using (new SPMonitoredScope(VideoSetEventReceiverIsVideoFileMonitoredScope, 10u, new SPSqlQueryCounter(0)))
			{
				string afterUrl = properties.AfterUrl;
				ULS.SendTraceTag(8778444u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "VideoSet EventReceiver: AfterUrl is {0}.", afterUrl);
				if (string.IsNullOrWhiteSpace(afterUrl))
				{
					ULS.SendTraceTag(8778445u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "VideoSet EventReceiver: early return since the AfterUrl of the item is null or empty.");
					return;
				}
				if (!VideoSetUtility.IsVideoFile(afterUrl, out fileName, out videoSetName, out var _))
				{
					ULS.SendTraceTag(8778446u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "VideoSet EventReceiver: early return since it is not a video file.");
					return;
				}
			}
			using (new SPMonitoredScope(VideoSetEventReceiverGrowUpMonitoredScope, 2147483647u, new SPSqlQueryCounter()))
			{
				SPWeb web = properties.Web;
				if (!CommonUtility.RoutingHelpers.IsRoutingEnabledInWeb(web))
				{
					TryGrowVideoFileIntoVideoSet(properties.ListItem, properties.List, web, fileName, videoSetName);
				}
			}
		}
	}

	internal static SPListItem TryGrowVideoFileIntoVideoSet(SPListItem item, SPList list, SPWeb web, string fileName, string videoSetName)
	{
		CommonUtilities.ConfirmNotNull(web, "web");
		CommonUtilities.ConfirmNotNull(list, "list");
		CommonUtilities.ConfirmNotNull(item, "item");
		SPListItem result = item;
		SPContentTypeId videoSetCTId = SPContentTypeId.Empty;
		if (VideoSetUtility.DoesListHasVideoSetContentType(list, out videoSetCTId))
		{
			SPFile file = item.File;
			CommonUtilities.ConfirmNotNull(file, "itemFile");
			ULS.SendTraceTag(1835742831u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "VideoSet EventReceiver: the length of the itemFile is {0}.", file.Length);
			SPFolder parentFolder = file.ParentFolder;
			CommonUtilities.ConfirmNotNull(parentFolder, "parentFolder");
			if (file.Length > 0)
			{
				if (!SPFolderHierarchy.IsInsideDocSetOrChildContentType(parentFolder, list, out var _, out var _) && !VideoSet.IsVideoSet(parentFolder.ProgID))
				{
					result = VideoSetGrowUp(web, item, parentFolder, videoSetCTId, fileName, videoSetName);
				}
				else if (VideoSet.IsVideoSet(parentFolder.ProgID))
				{
					ULS.SendTraceTag(1835742832u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "VideoSet EventReceiver: the item is in a video set.");
					if (!string.IsNullOrEmpty(CommonUtilities.GetUrlValueFromFieldIfContains(item.File.ParentFolder.Item, SPBuiltInFieldId.AlternateThumbnailUrl)))
					{
						ULS.SendTraceTag(791691u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "VideoSet EventReceiver: extracting metadata from additional video rendition.");
						VideoThumbnailingUtility.ExtractMetadata(item);
					}
				}
			}
			else if (!IsLargeFileFixEnabled())
			{
				VideoSetDeleteFakeItem(item);
				result = null;
			}
		}
		else
		{
			ULS.SendTraceTag(791690u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "VideoSet EventReceiver: no video set content type is present on the list - nothing to do.");
		}
		return result;
	}

	private static SPListItem VideoSetGrowUp(SPWeb web, SPListItem item, SPFolder parentFolder, SPContentTypeId videoSetCTId, string fileName, string videoSetName)
	{
		string text = VideoSetUtility.MakeUniqueVideoSetName(videoSetName, parentFolder, web, MaxTryNumber);
		ULS.SendTraceTag(1835742834u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoSet EventReceiver: the video set name is {0}.", text);
		VideoSet videoSet = VideoSet.CreateVideoSet(parentFolder, text, videoSetCTId);
		CommonUtilities.ConfirmNotNull(videoSet, "videoSet");
		ULS.SendTraceTag(1835742835u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoSet EventReceiver: the video set is successfully created.");
		string text2 = CommonUtilities.ConcatUrls(videoSet.ServerRelativeUrl, fileName);
		using (EventReceiverUtility.GetDisabledEventFiringScope())
		{
			SPFile file = web.GetFile(SPUrlUtility.CombineUrl(web.Url, item.Url));
			ULS.SendTraceTag(3541068u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "FeatureUsageEvent: Video uploaded to " + web.Url + " size is " + file.Length + " bytes .");
			file.MoveTo(text2, SPMoveOperations.BypassApprovePermission, requireWebFilePermission: false);
		}
		ULS.SendTraceTag(1835742836u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoSet EventReceiver: the video file is moved to {0}.", text2);
		videoSet.DefaultEncoding = text2;
		VideoThumbnailingUtility.ExtractThumbnailAndMetadata(videoSet);
		ULS.SendTraceTag(317632u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoSet EventReceiver: the thumbnail and metadata extractions are done.");
		if (string.IsNullOrEmpty(videoSet.PreviewImageUrl))
		{
			videoSet.PreviewImageUrl = CommonUtilities.ConcatUrls(web.Site.Url, "/Style Library/Media Player/VideoPreview.png");
		}
		videoSet.DefaultOwnerToCreatedBy();
		videoSet.Save();
		return videoSet.Item;
	}

	private static void VideoSetDeleteFakeItem(SPListItem item)
	{
		using (EventReceiverUtility.GetDisabledEventFiringScope())
		{
			ULS.SendTraceTag(1835742837u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "VideoSet EventReceiver: enter the fake video set grow up.");
			item.Delete();
			ULS.SendTraceTag(1835742838u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "VideoSet EventReceiver: leave the fake video set grow up.");
		}
	}

	internal static bool IsLargeFileFixEnabled()
	{
		if (SPContext.Current != null)
		{
			return VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.VideoPortalBugWaveAlpha);
		}
		return VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.VideoPortalBugWaveAlpha);
	}
}
