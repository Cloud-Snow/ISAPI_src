using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataModel;
using Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Tags;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Microsoft.Office.Server.Search.DelveApi.Utils;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;

[DataContract]
internal abstract class SharePointSearchResult
{
	private const string VideoPreviewUrlTemplate = "{0}&docid={1}&metadatatoken={2}";

	protected const string ProfileImageUrlTemplate = "{0}/people/profileimage?token={1}";

	private static readonly List<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> ExchangeSupportedPreviewItemTypes = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType>
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Word,
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.PowerPoint,
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Pdf
	};

	private static readonly HashSet<string> NonSupportedContentClassForOEmbed = new HashSet<string> { "STS_ListItem_Categories", "STS_ListItem_852", "STS_ListItem_Tasks", "STS_ListItem_GenericList", "STS_ListItem_544", "STS_List_DocumentLibrary" };

	private string owaRootUri;

	private string sharepointUri;

	private string videoPlayerUrlTemplate;

	private bool videoPlayerUrlTemplateLookupDone;

	protected string SharePointUri
	{
		get
		{
			if (ApiContext == null)
			{
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ContextNotSet, "Api context is not set.");
			}
			if (string.IsNullOrEmpty(sharepointUri))
			{
				Uri sharePointServerUrl = ApiContext.SharePointServerUrl;
				sharepointUri = string.Format(CultureInfo.InvariantCulture, "{0}://{1}", new object[2] { sharePointServerUrl.Scheme, sharePointServerUrl.Authority });
			}
			return sharepointUri;
		}
	}

	protected string OwaRootUri
	{
		get
		{
			if (ApiContext == null)
			{
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ContextNotSet, "Api context is not set.");
			}
			if (string.IsNullOrEmpty(owaRootUri))
			{
				Uri uri = null;
				if (!ApiContext.ClientPlatform.IsWebClient())
				{
					uri = ApiContext.ExchangeServerUrl;
				}
				owaRootUri = ((null == uri) ? string.Empty : string.Format(CultureInfo.InvariantCulture, "{0}://{1}", new object[2] { uri.Scheme, uri.Authority }));
			}
			return owaRootUri;
		}
	}

	protected Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext ApiContext { get; set; }

	public IList<string> AdditionalSelectProperties { get; set; }

	public Func<string> GetVideoPlayerUrlTemplate { get; set; }

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IPreviewUrlBuilder PreviewUrlBuilder { get; set; }

	public int ResultCount { get; set; }

	public int TotalResultCount { get; set; }

	public abstract IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> ParsePeople();

	public abstract IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> ParseContentItems(bool processEdges = true);

	public abstract IList<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem> ParseEmbedItems();

	public abstract IList<Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag> ParseActivityTags();

	public abstract IDictionary<ulong, IList<string>> ParseTags();

	public abstract IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.Edge> ParseTagEdges();

	public abstract ulong? ParseActivityTagId();

	public abstract void ParseOrgData(Microsoft.Office.Server.Search.DelveApi.DataModel.User user, Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties personProperties);

	public void SetApiContext(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext)
	{
		ApiContext = apiContext;
	}

	protected abstract string GetStringValue(object source, string propertyName, bool safeExtract = true);

	protected abstract bool GetBooleanValue(object source, string propertyName, bool defaultValue);

	protected abstract long GetLongValue(object source, string propertyName);

	protected abstract DateTime GetDateTimeValue(object source, string propertyName);

	protected abstract bool SafeGetObjectValue(object source, string propertyName, out object o, StringComparison propertyComparison = StringComparison.InvariantCulture);

	protected virtual string GeneratePreviewUrl(string siteId, string webId, string uniqueId, ulong docId, string token)
	{
		StringBuilder stringBuilder = new StringBuilder();
		string absoluteUri = ApiContext.ApiRootUrl.AbsoluteUri;
		stringBuilder.Append(absoluteUri);
		stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "/documents/preview?siteid={0}&webid={1}&uniqueid={2}&docid={3}&token={4}&clienttype={5}", WebUtility.UrlEncode(siteId), WebUtility.UrlEncode(webId), WebUtility.UrlEncode(uniqueId), docId.ToString(CultureInfo.InvariantCulture), WebUtility.UrlEncode(token), WebUtility.UrlEncode(ApiContext.ClientType));
		return stringBuilder.ToString();
	}

	private string GenerateExchangePreviewUrl(string listItemId)
	{
		StringBuilder stringBuilder = new StringBuilder();
		string absoluteUri = ApiContext.ApiRootUrl.AbsoluteUri;
		stringBuilder.Append(absoluteUri);
		stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "/documents/preview?listItemId={0}&clienttype={1}", new object[2]
		{
			WebUtility.UrlEncode(listItemId),
			WebUtility.UrlEncode(ApiContext.ClientType)
		});
		return stringBuilder.ToString();
	}

	private static IList<T> SafeAddToCollection<T>(IList<T> collection, T item) where T : class, new()
	{
		if (collection == null)
		{
			collection = new List<T>();
		}
		collection.Add(item);
		return collection;
	}

	protected Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag CreateActivityTagFromSearchRow(object fields)
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag activityTag = new Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag();
		activityTag.Id = (ulong)GetLongValue(fields, "DocId");
		activityTag.Title = GetStringValue(fields, "Title");
		return activityTag;
	}

	protected Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem CreateEmbedItemFromSearchRow(object fields)
	{
		string stringValue = GetStringValue(fields, "ContentClass");
		string stringValue2 = GetStringValue(fields, "Title");
		string stringValue3 = GetStringValue(fields, "ContentType");
		string stringValue4 = GetStringValue(fields, "FileExtension");
		string stringValue5 = GetStringValue(fields, "SecondaryFileExtension");
		if (NonSupportedContentClassForOEmbed.Contains(stringValue) || stringValue5 == "onetoc2" || stringValue3 == "Folder" || stringValue4 == "url" || stringValue2 == "OneNote_DeletedPages" || stringValue2 == "OneNote_RecycleBin")
		{
			ULS.SendTraceTag(7698254u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Requested content is not supported by Delve Embed");
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UnSupportedDelveEmbedContentRequested, "Requested content is not supported by Delve Embed", HttpStatusCode.NotAcceptable);
		}
		string stringValue6 = GetStringValue(fields, "FileType");
		string stringValue7 = GetStringValue(fields, "SiteTitle");
		string stringValue8 = GetStringValue(fields, "ContentTypeId");
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType contentItemType = GetContentItemType(stringValue, stringValue6, stringValue4, stringValue5, stringValue8);
		Uri rootUriWithoutExternalContent = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.GetRootUriWithoutExternalContent(ExtractFirstParsableUri(fields, "OriginalPath"), contentItemType);
		string uriString;
		try
		{
			uriString = ExtractRidrectUrlForContentItemAndValildate(fields, contentItemType);
		}
		catch (Microsoft.Office.Server.Search.DelveApi.VideoNotAvailableForTheClientException)
		{
			return null;
		}
		Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem embedItem = new Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem();
		embedItem.DocVizRequestParameters = new string[5]
		{
			GetStringValue(fields, "SiteId"),
			GetStringValue(fields, "WebId"),
			GetStringValue(fields, "UniqueId"),
			GetLongValue(fields, "DocId").ToString(CultureInfo.InvariantCulture),
			GetStringValue(fields, "DocumentPreviewMetadata")
		};
		embedItem.Counts = new Microsoft.Office.Server.Search.DelveApi.DataModel.ActivityCounts
		{
			Views = (int)GetLongValue(fields, "ViewCountLifeTime")
		};
		embedItem.DocumentPreview = new Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.Preview();
		embedItem.ItemType = contentItemType.ToString();
		embedItem.DocumentUrl = new Uri(uriString);
		embedItem.FileType = stringValue6;
		embedItem.Location = (Microsoft.Office.Server.Search.DelveApi.DelveConstants.OneDriveUrlIdentifierRegex.Match(rootUriWithoutExternalContent.ToString()).Success ? string.Format(DelveEmbedStrings.L_UsersOneDrive_Text, stringValue7) : stringValue7);
		embedItem.LocationUrl = rootUriWithoutExternalContent;
		embedItem.Summary = GetDescriptionForItem(stringValue5, fields);
		embedItem.Title = stringValue2;
		embedItem.FileExtension = stringValue4;
		embedItem.SecondaryFileExtension = stringValue5;
		return embedItem;
	}

	protected Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem CreateContentItemFromSearchRow(object fields)
	{
		ulong longValue = (ulong)GetLongValue(fields, "DocId");
		if (longValue == 0)
		{
			return null;
		}
		string siteAddress = null;
		string previewUrl = null;
		string address = ExtractFirstParsableUri(fields, "OriginalPath");
		string stringValue = GetStringValue(fields, "ContentClass");
		string stringValue2 = GetStringValue(fields, "Title");
		string stringValue3 = GetStringValue(fields, "SiteTitle");
		string stringValue4 = GetStringValue(fields, "FileType");
		string text = GetStringValue(fields, "ListId");
		string text2 = GetStringValue(fields, "ListItemId");
		string stringValue5 = GetStringValue(fields, "FileExtension");
		string stringValue6 = GetStringValue(fields, "SecondaryFileExtension");
		int views = (int)GetLongValue(fields, "ViewCountLifeTime");
		string stringValue7 = GetStringValue(fields, "AuthorOwsUser");
		string stringValue8 = GetStringValue(fields, "EditorOwsUser");
		DateTime dateTimeValue = GetDateTimeValue(fields, "LastModifiedTime");
		DateTime dateTimeValue2 = GetDateTimeValue(fields, "Created");
		string stringValue9 = GetStringValue(fields, "Edges");
		string stringValue10 = GetStringValue(fields, "ContentTypeId");
		string descriptionForItem = GetDescriptionForItem(stringValue6, fields);
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType contentItemType = GetContentItemType(stringValue, stringValue4, stringValue5, stringValue6, stringValue10);
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemSource contentItemSource = ((!(stringValue == "ExchangeAttachment")) ? Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemSource.SharePoint : Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemSource.Exchange);
		if (contentItemSource == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemSource.Exchange)
		{
			text = text ?? GetStringValue(fields, "ListID");
			text2 = text2 ?? GetStringValue(fields, "ListItemID");
		}
		if (contentItemSource == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemSource.Exchange && !GenerateOwaAttachmentUrls(contentItemType, text, text2, stringValue5, stringValue2, out address, out siteAddress, out previewUrl))
		{
			ULS.SendTraceTag(7201043u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Unable to generate OWA attachment URLs for docId={0} from listId={1}, listItemId={2} fileExtension={3}", longValue, text, text2, stringValue5);
			return null;
		}
		if (address == null)
		{
			ULS.SendTraceTag(7201044u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "No document address for docId={0}", longValue);
			return null;
		}
		Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem contentItem = new Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem();
		contentItem.DocId = longValue;
		contentItem.Address = address;
		contentItem.Title = stringValue2;
		contentItem.Summary = descriptionForItem;
		contentItem.SiteTitle = stringValue3;
		contentItem.Counts = new Microsoft.Office.Server.Search.DelveApi.DataModel.ActivityCounts
		{
			Views = views
		};
		contentItem.ItemType = contentItemType;
		contentItem.ItemSource = contentItemSource;
		contentItem.LastModified = dateTimeValue.ToUniversalTime();
		Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem contentItem2 = contentItem;
		if (siteAddress == null)
		{
			Uri rootUri = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.GetRootUri(contentItem2);
			if (rootUri != null)
			{
				contentItem2.SiteAddress = rootUri.AbsoluteUri;
			}
		}
		else
		{
			contentItem2.SiteAddress = siteAddress;
		}
		string stringValue11 = GetStringValue(fields, "SiteId");
		string stringValue12 = GetStringValue(fields, "WebId");
		string stringValue13 = GetStringValue(fields, "UniqueId");
		string stringValue14 = GetStringValue(fields, "DocumentPreviewMetadata");
		if (string.IsNullOrEmpty(previewUrl))
		{
			previewUrl = ExtractFirstParsableUri(fields, "ServerRedirectedPreviewURL", "PictureThumbnailURL");
		}
		if (contentItem2.ItemType == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.ExternalContent)
		{
			if (!string.IsNullOrEmpty(previewUrl))
			{
				contentItem2.PreviewInfo = ExtractPreviewMetadata(stringValue14, contentItem2, stringValue11, stringValue12, stringValue13, previewUrl);
			}
		}
		else if (contentItem2.ItemSource == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemSource.Exchange)
		{
			if (!string.IsNullOrEmpty(previewUrl))
			{
				contentItem2.PreviewInfo = new Microsoft.Office.Server.Search.DelveApi.DataModel.PreviewInfo
				{
					Address = previewUrl
				};
			}
		}
		else
		{
			contentItem2.PreviewInfo = ExtractPreviewMetadata(stringValue14, contentItem2, stringValue11, stringValue12, stringValue13);
		}
		try
		{
			contentItem2.RedirectAddress = ExtractRidrectUrlForContentItemAndValildate(fields, contentItem2.ItemType);
		}
		catch (Microsoft.Office.Server.Search.DelveApi.VideoNotAvailableForTheClientException)
		{
			return null;
		}
		List<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityDataEdge> list = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityDataEdge>();
		foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.Edge edge in GetEdges(stringValue9))
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeProperties properties = edge.Properties;
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType action;
			try
			{
				action = (Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType)properties.Action;
			}
			catch (InvalidCastException)
			{
				continue;
			}
			if (action == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ModifiedTidbit || action == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.LikedTidbit || action == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ViewedTidbit || action == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Modified || action == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ActivityTagFollow)
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityDataEdge activityDataEdge = new Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityDataEdge();
				activityDataEdge.Action = action;
				activityDataEdge.ActorId = edge.ActorId;
				activityDataEdge.Time = DateTime.Parse(edge.Properties.Time).ToUniversalTime();
				activityDataEdge.Weight = edge.Properties.Weight;
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityDataEdge activityDataEdge2 = activityDataEdge;
				if (action == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ViewedTidbit)
				{
					activityDataEdge2.ViewCount = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.GetViewCountFromBlob(edge.Properties.Blob);
					if (contentItem2.Counts.Views < activityDataEdge2.ViewCount)
					{
						contentItem2.Counts.Views = activityDataEdge2.ViewCount;
					}
				}
				else
				{
					activityDataEdge2.OtherActorId = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.GetActorIdFromBlob(edge.Properties.Blob);
				}
				if (action == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ActivityTagFollow)
				{
					contentItem2.FavoritedAt = activityDataEdge2.Time;
				}
				list.Add(activityDataEdge2);
			}
			else if (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SearchResultsFederator.SpoEdgesToFederate != null && Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SearchResultsFederator.SpoEdgesToFederate.Contains(action))
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityDataEdge activityDataEdge3 = new Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityDataEdge();
				activityDataEdge3.Action = action;
				activityDataEdge3.ActorId = edge.ActorId;
				activityDataEdge3.Time = DateTime.Parse(edge.Properties.Time).ToUniversalTime();
				activityDataEdge3.Weight = edge.Properties.Weight;
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityDataEdge item = activityDataEdge3;
				list.Add(item);
			}
			if (action == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Liked)
			{
				contentItem2.LikedByMe = true;
			}
		}
		Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.GetNameAndEmailAddressFromUserProperty(stringValue7, out var name, out var email);
		Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.GetNameAndEmailAddressFromUserProperty(stringValue8, out var name2, out var email2);
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityData activityData = new Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityData();
		activityData.AuthorEmail = email;
		activityData.AuthorName = name;
		activityData.EditorEmail = email2;
		activityData.EditorName = name2;
		activityData.LastModified = contentItem2.LastModified;
		activityData.Created = dateTimeValue2.ToUniversalTime();
		activityData.Edges = list;
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityData internalActivityData = activityData;
		contentItem2.InternalActivityData = internalActivityData;
		if (AdditionalSelectProperties != null)
		{
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItemProperty> list2 = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItemProperty>();
			foreach (string additionalSelectProperty in AdditionalSelectProperties)
			{
				if (SafeGetObjectValue(fields, additionalSelectProperty, out var o, StringComparison.InvariantCultureIgnoreCase))
				{
					string value = ((o == null) ? null : string.Format(CultureInfo.InvariantCulture, "{0}", new object[1] { o }));
					list2.Add(new Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItemProperty(additionalSelectProperty, value));
				}
			}
			contentItem2.Properties = list2;
		}
		return contentItem2;
	}

	private string GetDescriptionForItem(string secondaryFileExtension, object fields)
	{
		string stringValue = GetStringValue(fields, "HitHighlightedSummary");
		string text = ((secondaryFileExtension == "mp4") ? GetStringValue(fields, "Description") : null);
		if (string.IsNullOrWhiteSpace(text) && stringValue != null)
		{
			text = WebUtility.HtmlDecode(stringValue).Replace("<ddd/>", "…").Replace("<c0>", string.Empty)
				.Replace("</c0>", string.Empty)
				.Replace("\r", string.Empty)
				.Replace("\n", " ");
		}
		return text;
	}

	private string ExtractRidrectUrlForContentItemAndValildate(object fields, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType type)
	{
		string text = ExtractFirstParsableUri(fields, "ServerRedirectedURL", "DefaultEncodingURL");
		if (type == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Video)
		{
			if (!videoPlayerUrlTemplateLookupDone)
			{
				videoPlayerUrlTemplateLookupDone = true;
				try
				{
					videoPlayerUrlTemplate = GetVideoPlayerUrlTemplate();
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(8938122u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Could not get video player URL template: {0}", ex);
				}
			}
			if (string.IsNullOrEmpty(videoPlayerUrlTemplate) || !"2".Equals(GetStringValue(fields, "VideoProcessingStatus")))
			{
				throw new Microsoft.Office.Server.Search.DelveApi.VideoNotAvailableForTheClientException();
			}
			return string.Format(CultureInfo.InvariantCulture, videoPlayerUrlTemplate, new object[1] { text });
		}
		return text;
	}

	private bool GenerateOwaAttachmentUrls(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType contentItemType, string listId, string listItemId, string fileExtension, string title, out string address, out string siteAddress, out string previewUrl)
	{
		if (listId == null || listItemId == null || fileExtension == null)
		{
			address = null;
			siteAddress = null;
			previewUrl = null;
			return false;
		}
		address = string.Format(CultureInfo.InvariantCulture, "{0}/owa/?viewmodel=IAttachmentViewModelPopoutFactory&AttachmentId={1}&ItemId={2}&AttachmentName={3}.{4}", OwaRootUri, WebUtility.UrlEncode(listItemId), WebUtility.UrlEncode(listId), WebUtility.UrlEncode(title), WebUtility.UrlEncode(fileExtension));
		siteAddress = string.Format(CultureInfo.InvariantCulture, "{0}/owa/?viewmodel=ReadMessageItem&ItemID={1}", new object[2]
		{
			OwaRootUri,
			WebUtility.UrlEncode(listId)
		});
		if (ExchangeSupportedPreviewItemTypes.Contains(contentItemType))
		{
			if (ApiContext.LegacyExoPreviewAddressOverride)
			{
				previewUrl = string.Format(CultureInfo.InvariantCulture, "{0}/owa/service.svc/s/GetAttachmentPreview?id={1}", new object[2]
				{
					OwaRootUri,
					WebUtility.UrlEncode(listItemId)
				});
			}
			else
			{
				previewUrl = GenerateExchangePreviewUrl(listItemId);
			}
		}
		else
		{
			previewUrl = null;
		}
		return true;
	}

	private Microsoft.Office.Server.Search.DelveApi.DataModel.PreviewInfo ExtractPreviewMetadata(string previewJson, Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem contentItem, string siteId, string webId, string uniqueId, string previewUrl = null)
	{
		string text = string.Empty;
		int? width = null;
		int? height = null;
		if (!string.IsNullOrEmpty(previewJson))
		{
			Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.DocumentPreviewMetadata documentPreviewMetadata = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.DeserializeJson<Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.DocumentPreviewMetadata>(previewJson);
			if (documentPreviewMetadata != null)
			{
				Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.DocumentPreviewMetadataItem documentPreviewMetadataItem = documentPreviewMetadata.previews.FirstOrDefault();
				if (documentPreviewMetadataItem != null)
				{
					width = documentPreviewMetadataItem.w;
					height = documentPreviewMetadataItem.h;
					text = documentPreviewMetadata.token;
				}
			}
		}
		if (string.IsNullOrEmpty(previewUrl))
		{
			ulong docId = contentItem.DocId;
			string address = contentItem.Address;
			if (address.EndsWith("?VideoPreview=1"))
			{
				string text2 = address.Replace("&", "%26").Replace("+", "%2B");
				previewUrl = string.Format(CultureInfo.InvariantCulture, "{0}&docid={1}&metadatatoken={2}", new object[3] { text2, docId, text });
			}
			else if (!string.IsNullOrEmpty(siteId) && !string.IsNullOrEmpty(webId) && !string.IsNullOrEmpty(uniqueId))
			{
				previewUrl = ((PreviewUrlBuilder == null) ? GeneratePreviewUrl(siteId, webId, uniqueId, docId, text) : PreviewUrlBuilder.BuildPreviewUrl(siteId, webId, uniqueId, docId, text));
			}
		}
		if (string.IsNullOrEmpty(previewUrl))
		{
			return null;
		}
		if (!width.HasValue)
		{
			width = 0;
			height = 0;
		}
		Microsoft.Office.Server.Search.DelveApi.DataModel.PreviewInfo previewInfo = new Microsoft.Office.Server.Search.DelveApi.DataModel.PreviewInfo();
		previewInfo.Address = previewUrl;
		previewInfo.Width = width;
		previewInfo.Height = height;
		return previewInfo;
	}

	private string ExtractFirstParsableUri(object fields, params string[] uriFieldNames)
	{
		foreach (string propertyName in uriFieldNames)
		{
			string stringValue = GetStringValue(fields, propertyName);
			string text = ParseIntoAbsoluteUri(stringValue);
			if (!string.IsNullOrEmpty(text))
			{
				return text;
			}
		}
		return null;
	}

	private string ParseIntoAbsoluteUri(string uri)
	{
		if (!string.IsNullOrEmpty(uri))
		{
			try
			{
				return new Uri(uri, UriKind.Absolute).AbsoluteUri;
			}
			catch (Exception)
			{
				try
				{
					return new Uri(SharePointUri + "/" + uri, UriKind.Absolute).AbsoluteUri;
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(7201045u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Error creating URI from '{0}': {1}", uri, ex2.Message);
				}
			}
		}
		return null;
	}

	private static IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.Edge> GetEdges(string edgesJson)
	{
		if (string.IsNullOrEmpty(edgesJson))
		{
			return new List<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.Edge>();
		}
		DataContractJsonSerializer dataContractJsonSerializer = new DataContractJsonSerializer(typeof(IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.Edge>), new Type[2]
		{
			typeof(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.Edge),
			typeof(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeProperties)
		});
		byte[] bytes = Encoding.UTF8.GetBytes(edgesJson);
		using MemoryStream stream = new MemoryStream(bytes);
		return (IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.Edge>)dataContractJsonSerializer.ReadObject(stream);
	}

	internal static Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType GetContentItemType(string contentClass, string fileType, string fileExtension, string secondaryFileExtension, string contentTypeId)
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType contentItemType = Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Unknown;
		if (!string.IsNullOrEmpty(contentTypeId) && contentTypeId.StartsWith("0x010100DA3A7E6E3DB34DFF8FDEDE1F4EBAF95D", StringComparison.InvariantCultureIgnoreCase))
		{
			contentItemType = Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Story;
		}
		else if (!string.IsNullOrEmpty(contentTypeId) && contentTypeId.StartsWith("0x010100F3754F12A9B6490D9622A01FE9D8F012", StringComparison.InvariantCultureIgnoreCase))
		{
			contentItemType = Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Video;
		}
		else if (!string.IsNullOrEmpty(contentClass) && contentClass.Equals("externallink", StringComparison.InvariantCultureIgnoreCase))
		{
			contentItemType = Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.ExternalContent;
		}
		if (contentItemType == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Other || contentItemType == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Unknown)
		{
			contentItemType = Microsoft.Office.Server.Search.DelveApi.Utils.ContentItemTypeHelper.GetTypeFromContentClass(contentClass);
		}
		if (contentItemType == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Other || contentItemType == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Unknown)
		{
			contentItemType = Microsoft.Office.Server.Search.DelveApi.Utils.ContentItemTypeHelper.GetTypeFromFileExtension(secondaryFileExtension ?? fileType ?? fileExtension);
		}
		return contentItemType;
	}

	protected void CreateTagsFromSearchRow(object fields, Dictionary<ulong, IList<string>> tagsMap)
	{
		string stringValue = GetStringValue(fields, "Edges");
		foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.Edge edge in GetEdges(stringValue))
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeProperties properties = edge.Properties;
			int action = properties.Action;
			if (action == 1046)
			{
				ulong actorId = edge.ActorId;
				string stringFromBlobContent = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.GetStringFromBlobContent(edge.Properties.BlobContent);
				if (!tagsMap.ContainsKey(actorId))
				{
					tagsMap.Add(actorId, new List<string> { stringFromBlobContent });
				}
				else
				{
					tagsMap[actorId].Add(stringFromBlobContent);
				}
			}
		}
	}

	protected IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.Edge> CreateTagEdgesFromSearchRow(object fields)
	{
		string stringValue = GetStringValue(fields, "Edges");
		return (from e in GetEdges(stringValue)
			where e.Properties.Action == 1046
			select e).ToList();
	}

	protected ulong? CreateActivityTagIdFromSearchRow(object fields)
	{
		ulong longValue = (ulong)GetLongValue(fields, "DocId");
		if (longValue == 0)
		{
			return null;
		}
		return longValue;
	}

	protected Microsoft.Office.Server.Search.DelveApi.DataModel.User CreateUserFromSearchRow(object fields)
	{
		ulong num = 0uL;
		try
		{
			num = (ulong)GetLongValue(fields, "DocId");
			string stringValue = GetStringValue(fields, "AADObjectID");
			if (num == 0)
			{
				ULS.SendTraceTag(7206083u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "The user object returned from search contained no doc ID");
				return null;
			}
			Guid result = Guid.Empty;
			if (!Guid.TryParse(stringValue, out result))
			{
				ULS.SendTraceTag(8938123u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "The user object returned from search contained no AadObjectID, or it was in invalid format: {0}", stringValue);
			}
			string stringValue2 = GetStringValue(fields, "PreferredName");
			string stringValue3 = GetStringValue(fields, "Department");
			string stringValue4 = GetStringValue(fields, "Jobtitle");
			string stringValue5 = GetStringValue(fields, "UserName");
			string stringValue6 = GetStringValue(fields, "OfficeNumber");
			string stringValue7 = GetStringValue(fields, "WorkPhone");
			string stringValue8 = GetStringValue(fields, "SipAddress");
			string stringValue9 = GetStringValue(fields, "AccountName");
			string stringValue10 = GetStringValue(fields, "WorkEmail");
			string stringValue11 = GetStringValue(fields, "PictureURL");
			string profileImageUrl = GetProfileImageUrl(stringValue5, stringValue11);
			bool booleanValue = GetBooleanValue(fields, "OfficeGraphEnabled", defaultValue: true);
			Microsoft.Office.Server.Search.DelveApi.DataModel.User user = new Microsoft.Office.Server.Search.DelveApi.DataModel.User();
			user.ActorId = num;
			user.FullName = stringValue2;
			user.Email = stringValue5;
			user.Department = stringValue3;
			user.JobTitle = stringValue4;
			user.ProfileImageAddress = profileImageUrl;
			user.OfficeLocation = stringValue6;
			user.AadObjectId = result;
			user.WorkEmail = stringValue10;
			user.HasOptedOut = !booleanValue;
			user.WorkPhone = stringValue7;
			user.SipAddress = stringValue8;
			user.AccountName = stringValue9;
			return user;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7206084u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Failed to create user object from doc ID {0}: {1}", num, ex);
			return null;
		}
	}

	protected void AddUserOrgDataFromSearchRow(object fields, Microsoft.Office.Server.Search.DelveApi.DataModel.User user, Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties personProperties)
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.User user2 = CreateUserFromSearchRow(fields);
		if (user2 == null)
		{
			return;
		}
		string stringValue = GetStringValue(fields, "Edges");
		foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.Edge edge in GetEdges(stringValue))
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeProperties properties = edge.Properties;
			if (properties == null)
			{
				continue;
			}
			switch ((Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType)properties.Action)
			{
			case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.OrgColleague:
				if (personProperties.HasFlag(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.Peers))
				{
					user.Peers = SafeAddToCollection(user.Peers, user2);
				}
				break;
			case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.OrgDirect:
				if (personProperties.HasFlag(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.Directs))
				{
					user.Directs = SafeAddToCollection(user.Directs, user2);
				}
				break;
			case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.OrgManager:
				if (personProperties.HasFlag(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.Manager))
				{
					user.Managers = SafeAddToCollection(user.Managers, user2);
				}
				break;
			case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.PeopleRelation:
				user2.SocialWeight = edge.Properties.Weight;
				if (user.ActorId == user2.ActorId)
				{
					user.SocialWeight = user2.SocialWeight;
				}
				if (personProperties.HasFlag(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.RelatedPeople) && user.IsMe)
				{
					Microsoft.Office.Server.Search.DelveApi.DataModel.User user5 = new Microsoft.Office.Server.Search.DelveApi.DataModel.User(user2);
					user5.SortRank = edge.Properties.Weight;
					Microsoft.Office.Server.Search.DelveApi.DataModel.User item3 = user5;
					user.RelatedPeople = SafeAddToCollection(user.RelatedPeople, item3);
				}
				break;
			case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.WorkingWith:
			{
				if (user2.ActorId == user.ActorId)
				{
					break;
				}
				if (personProperties.HasFlag(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.BothWorkWith) && edge.ActorId != user.ActorId && user2.ActorId != user.ActorId)
				{
					Microsoft.Office.Server.Search.DelveApi.DataModel.User user3 = new Microsoft.Office.Server.Search.DelveApi.DataModel.User(user2);
					user3.SortRank = edge.Properties.Weight;
					Microsoft.Office.Server.Search.DelveApi.DataModel.User item = user3;
					user.CommonColleagues = SafeAddToCollection(user.CommonColleagues, item);
					break;
				}
				Microsoft.Office.Server.Search.DelveApi.DataModel.User user4 = new Microsoft.Office.Server.Search.DelveApi.DataModel.User(user2);
				user4.SortRank = edge.Properties.Weight;
				Microsoft.Office.Server.Search.DelveApi.DataModel.User item2 = user4;
				if (user.IsMe || edge.ActorId == user.ActorId)
				{
					user.WorkingWith = SafeAddToCollection(user.WorkingWith, item2);
				}
				break;
			}
			}
		}
	}

	protected virtual string GetProfileImageUrl(string email, string sharePointProfileImageUrl)
	{
		bool exoProfileImagesOverride = ApiContext.ExoProfileImagesOverride;
		string buffer = string.Format(CultureInfo.InvariantCulture, "{0}|{1}", new object[2]
		{
			exoProfileImagesOverride ? "exo" : "spo",
			exoProfileImagesOverride ? email : sharePointProfileImageUrl
		});
		return string.Format(CultureInfo.InvariantCulture, "{0}/people/profileimage?token={1}", new object[2]
		{
			ApiContext.ApiRootUrl,
			WebUtility.UrlEncode(Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.CompressAndBase64EncodeString(buffer))
		});
	}
}
