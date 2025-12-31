using System;
using System.Security.Permissions;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.DocumentManagement.MetadataNavigation;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.DocumentManagement.DocSite;

/// <summary>Receives data that describes how to set up and configure the Document Center site template.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class SetupDocSiteFeatureReceiver : SPFeatureReceiver
{
	private const int DefaultObjectCacheSize = 100;

	private const int DefaultCBQTimeToLive = 3600;

	private const int DefaultCBQMultiplier = 3;

	private const string DocumentCenterDefaultCBQItemStyle = "WithDocIcon";

	private static SPQuickLaunchHeading[] QuickLaunchLinkIdsToRemove = new SPQuickLaunchHeading[3]
	{
		SPQuickLaunchHeading.Pictures,
		SPQuickLaunchHeading.Discussions,
		SPQuickLaunchHeading.Survey
	};

	/// <param name="properties"></param>
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(3539605u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.High, "FeatureUsageEvent: Document Center Creation Began");
		SPWeb web = GetWeb(properties);
		SPSite site = web.Site;
		SPList list = EcmCommonUrls.GetList(web, EcmCommonUrls.Id.DocumentsLib);
		bool flag = false;
		if (!list.ContentTypesEnabled)
		{
			list.ContentTypesEnabled = true;
			flag = true;
		}
		if (!list.EnableVersioning)
		{
			list.EnableVersioning = true;
			list.EnableMinorVersions = true;
			flag = true;
		}
		if (!list.ForceCheckout)
		{
			list.ForceCheckout = true;
			flag = true;
		}
		if (flag)
		{
			list.Update();
			flag = false;
		}
		if (!ListContainsContentType(list, SPBuiltInContentTypeId.LinkToDocument))
		{
			list.ContentTypes.Add(web.AvailableContentTypes[SPBuiltInContentTypeId.LinkToDocument]);
		}
		if (web.Site.Features[Microsoft.Office.DocumentManagement.Internal.DlcFeatureIds.DocSet] != null)
		{
			if (!ListContainsContentType(list, DlcContentTypeIds.DocumentSet))
			{
				list.ContentTypes.Add(web.AvailableContentTypes[DlcContentTypeIds.DocumentSet]);
			}
		}
		else
		{
			ULS.SendTraceTag(880440691u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Unexpected, "Document Sets feature is not activated on this site collection.");
		}
		if (web.Features[Microsoft.Office.DocumentManagement.Internal.DlcFeatureIds.MetadataNav] != null)
		{
			MetadataNavigationSettings metadataNavigationSettings = MetadataNavigationSettings.GetMetadataNavigationSettings(list);
			if (!metadataNavigationSettings.ConfiguredHierarchies.Contains(MetadataNavigationItem.SpecialFieldIdFolder))
			{
				metadataNavigationSettings.AddConfiguredHierarchy(MetadataNavigationHierarchy.CreateFolderHierarchy());
			}
			Guid guid = new Guid("{23F27201-BEE3-471e-B2E7-B64FD8B7CA38}");
			if (!metadataNavigationSettings.ConfiguredKeyFilters.Contains(guid))
			{
				SPField sPField = null;
				try
				{
					sPField = list.Fields[guid];
				}
				catch (ArgumentException)
				{
					ULS.SendTraceTag(963079524u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.High, "Metadata Keyword field (ID={0}) does not exist on this list {1}", "{23F27201-BEE3-471e-B2E7-B64FD8B7CA38}", list.Title);
				}
				if (sPField != null)
				{
					metadataNavigationSettings.AddConfiguredKeyFilter(new MetadataNavigationKeyFilter(list.Fields[guid]));
				}
			}
			if (!metadataNavigationSettings.ConfiguredKeyFilters.Contains(SPBuiltInFieldId.Modified))
			{
				metadataNavigationSettings.AddConfiguredKeyFilter(new MetadataNavigationKeyFilter(list.Fields[SPBuiltInFieldId.Modified]));
			}
			MetadataNavigationSettings.SetMetadataNavigationSettings(list, metadataNavigationSettings);
		}
		else
		{
			ULS.SendTraceTag(880440692u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Unexpected, "Metadata navigation feature is not activated on this web.");
		}
		if (site.Features[FeatureIds.PublishingResources] != null)
		{
			bool bAddRatings = site.Features[Microsoft.SharePoint.Publishing.Internal.DlcFeatureIds.Ratings] != null;
			EnsureCBQWebParts(web, bAddRatings);
		}
		else
		{
			ULS.SendTraceTag(963079525u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Publishing resources feature is not activated on this site collection.");
		}
		CommonUtility.RemoveQuickLaunchHeadings(web, QuickLaunchLinkIdsToRemove);
		if (web.IsRootWeb)
		{
			SiteCacheSettingsWriter siteCacheSettingsWriter = new SiteCacheSettingsWriter(site);
			siteCacheSettingsWriter.ObjectCacheSize = 100;
			siteCacheSettingsWriter.CbqFlushOnSiteChange = false;
			siteCacheSettingsWriter.CbqFlushOnTimeChange = true;
			siteCacheSettingsWriter.CbqTimeToLive = 3600;
			siteCacheSettingsWriter.CbqMultiplier = 3;
			siteCacheSettingsWriter.Update();
		}
		ULS.SendTraceTag(3539606u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.High, "FeatureUsageEvent: Document Center Creation Ended");
	}

	private static bool ListContainsContentType(SPList list, SPContentTypeId contentTypeId)
	{
		foreach (SPContentType contentType in list.ContentTypes)
		{
			if (contentType.Id.Equals(contentTypeId) || contentType.Id.IsChildOf(contentTypeId))
			{
				return true;
			}
		}
		return false;
	}

	/// <param name="properties"></param>
	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
	}

	private static SPWeb GetWeb(SPFeatureReceiverProperties properties)
	{
		object parent = properties.Feature.Parent;
		return (SPWeb)parent;
	}

	/// <param name="properties"></param>
	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	/// <param name="properties"></param>
	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	private static void EnsureCBQWebParts(SPWeb web, bool bAddRatings)
	{
		SPList list = EcmCommonUrls.GetList(web, EcmCommonUrls.Id.DocumentsLib);
		if (list == null)
		{
			ULS.SendTraceTag(1647785585u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Missing default Documents list for web {0}.", web.Url);
			return;
		}
		string listGuid = list.ID.ToString("B");
		string text = "Right";
		ULS.SendTraceTag(963079526u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Setting content query web part for web={0} in zone={1}.", web.Url, text);
		SPLimitedWebPartManager limitedWebPartManager = web.GetLimitedWebPartManager("default.aspx", PersonalizationScope.Shared);
		bAddRatings = bAddRatings && web.Site.CompatibilityLevel == 14;
		if (bAddRatings)
		{
			ContentByQueryWebPart contentByQueryWebPart = new ContentByQueryWebPart();
			contentByQueryWebPart.Title = "$Resources:dlccore,HighRatingDocs;";
			contentByQueryWebPart.Description = "$Resources:dlccore,HighRatingDocsDesc;";
			contentByQueryWebPart.ChromeType = PartChromeType.TitleAndBorder;
			contentByQueryWebPart.ChromeState = PartChromeState.Normal;
			contentByQueryWebPart.WebUrl = web.ServerRelativeUrl;
			contentByQueryWebPart.ListGuid = listGuid;
			contentByQueryWebPart.ItemStyle = "WithDocIcon";
			contentByQueryWebPart.BaseType = "1";
			contentByQueryWebPart.ItemLimit = 10;
			contentByQueryWebPart.SortBy = "AverageRating";
			contentByQueryWebPart.SortByFieldType = "AverageRating";
			contentByQueryWebPart.SortByDirection = ContentByQueryWebPart.SortDirection.Desc;
			limitedWebPartManager.AddWebPart(contentByQueryWebPart, text, 1);
			RatingsUtility.EnsureRatingsFieldsForList(list);
			ContentIterator.EnsureFieldIndexed(list, FieldId.AverageRatings);
		}
		text = "Left";
		ULS.SendTraceTag(1647669041u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Setting content query web part for web={0} in zone={1}.", web.Url, text);
		ContentByQueryWebPart contentByQueryWebPart2 = new ContentByQueryWebPart();
		contentByQueryWebPart2.Title = "$Resources:dlccore,NewestDocuments;";
		contentByQueryWebPart2.Description = "$Resources:dlccore,NewestDocumentsDesc;";
		contentByQueryWebPart2.ChromeType = PartChromeType.TitleAndBorder;
		contentByQueryWebPart2.ChromeState = PartChromeState.Normal;
		contentByQueryWebPart2.WebUrl = web.ServerRelativeUrl;
		contentByQueryWebPart2.ListGuid = listGuid;
		contentByQueryWebPart2.ItemStyle = "WithDocIcon";
		contentByQueryWebPart2.BaseType = "1";
		contentByQueryWebPart2.ItemLimit = 10;
		contentByQueryWebPart2.SortBy = ContentByQueryWebPartConstants.createdColumnName;
		contentByQueryWebPart2.SortByFieldType = "DateTime";
		contentByQueryWebPart2.SortByDirection = ContentByQueryWebPart.SortDirection.Desc;
		contentByQueryWebPart2.UseCache = false;
		limitedWebPartManager.AddWebPart(contentByQueryWebPart2, text, 2);
		if (!bAddRatings)
		{
			text = "Right";
			ULS.SendTraceTag(2479956u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Setting content query web part for web={0} in zone={1}.", web.Url, text);
		}
		ContentByQueryWebPart contentByQueryWebPart3 = new ContentByQueryWebPart();
		contentByQueryWebPart3.Title = "$Resources:dlccore,DocsModifiedByMe;";
		contentByQueryWebPart3.Description = "$Resources:dlccore,DocsModifiedByMeDesc;";
		contentByQueryWebPart3.ChromeType = PartChromeType.TitleAndBorder;
		contentByQueryWebPart3.ChromeState = PartChromeState.Normal;
		contentByQueryWebPart3.WebUrl = web.ServerRelativeUrl;
		contentByQueryWebPart3.ListGuid = listGuid;
		contentByQueryWebPart3.ItemStyle = "WithDocIcon";
		contentByQueryWebPart3.BaseType = "1";
		contentByQueryWebPart3.ItemLimit = 10;
		contentByQueryWebPart3.FilterField1 = ContentByQueryWebPartConstants.editorColumnName;
		contentByQueryWebPart3.FilterOperator1 = ContentByQueryWebPart.FilterFieldQueryOperator.Eq;
		contentByQueryWebPart3.FilterValue1 = "[ME]";
		contentByQueryWebPart3.SortBy = ContentByQueryWebPartConstants.modifiedColumnName;
		contentByQueryWebPart3.SortByFieldType = "DateTime";
		contentByQueryWebPart3.SortByDirection = ContentByQueryWebPart.SortDirection.Desc;
		limitedWebPartManager.AddWebPart(contentByQueryWebPart3, text, 4);
		ContentIterator.EnsureFieldIndexed(list, SPBuiltInFieldId.Editor);
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.DocumentManagement.DocSite.SetupDocSiteFeatureReceiver" /> object.</summary>
	public SetupDocSiteFeatureReceiver()
	{
	}
}
