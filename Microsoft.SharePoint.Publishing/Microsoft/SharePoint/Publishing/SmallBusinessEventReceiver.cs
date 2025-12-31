using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SmallBusinessEventReceiver : SPItemEventReceiver
{
	private const string receiverName = "Small Business Website Event Receiver";

	private static readonly Type receiverType = typeof(SmallBusinessEventReceiver);

	private static readonly string assemblyName = receiverType.Assembly.FullName;

	private static readonly string className = receiverType.FullName;

	public static void Register(SPWeb web)
	{
		CommonUtilities.ConfirmNotNull(web, "web");
		SPEventReceiverDefinitionCollection pagesLibraryEventReceivers = GetPagesLibraryEventReceivers(web);
		try
		{
			ULS.SendTraceTag(4802465u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "SmallBusinessWebsiteEventReceiver: Adding to Pages Library on web {0}", web.Url);
			AddEventHandler(pagesLibraryEventReceivers);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4802466u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "SmallBusinessWebsiteEventReceiver: Exception thrown during registering SmallBusinessWebsiteEventReceiver on web {0} with excetion {1}.", web.Url, ex);
			throw;
		}
	}

	public static void Unregister(SPWeb web)
	{
		CommonUtilities.ConfirmNotNull(web, "web");
		SPEventReceiverDefinitionCollection pagesLibraryEventReceivers = GetPagesLibraryEventReceivers(web);
		try
		{
			CommonUtilities.RemoveEventHandler(pagesLibraryEventReceivers, "Small Business Website Event Receiver", SPEventReceiverType.ItemDeleting);
			ULS.SendTraceTag(4802467u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "SmallBusinessWebsiteEventReceiver: Successfully removed SmallBusinessWebsiteEventReceiver from pages library on web {0}.", web.Url);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4802496u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "SmallBusinessWebsiteEventReceiver: Exception thrown during unregistration of SmallBusinessWebsiteEventReceiver on web {0} with exception {1}.", web.Url, ex);
			throw;
		}
	}

	public override void ItemDeleting(SPItemEventProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		using (new SPMonitoredScope("SmallBusinessWebsiteEventReceiver: Block Deleting."))
		{
			if (!CancelIfRestricted(properties))
			{
				base.ItemDeleting(properties);
			}
		}
	}

	private static SPEventReceiverDefinitionCollection GetPagesLibraryEventReceivers(SPWeb web)
	{
		SPList sPList = null;
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		if (publishingWeb != null)
		{
			sPList = publishingWeb.PagesList;
		}
		return sPList?.EventReceivers;
	}

	private static void AddEventHandler(SPEventReceiverDefinitionCollection eventReceivers)
	{
		CommonUtilities.ConfirmNotNull(eventReceivers, "eventReceivers");
		CommonUtilities.AddEventHandler(eventReceivers, "Small Business Website Event Receiver", assemblyName, className, SPEventReceiverType.ItemDeleting, 103, SPEventReceiverSynchronization.Synchronous);
		ULS.SendTraceTag(4802497u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SmallBusinessWebsiteEventReceiver: Successfully added SmallBusinessWebsiteEventReceiver to eventreveivers");
	}

	private static bool CancelIfRestricted(SPItemEventProperties properties)
	{
		if (IsItemBlogPage(properties))
		{
			properties.Status = SPEventReceiverStatus.CancelWithError;
			properties.ErrorMessage = Resources.GetString("PublicSitesEventReceiverBlogPagesDeletionErrorMsg");
			return true;
		}
		return false;
	}

	private static bool IsItemBlogPage(SPItemEventProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		if (properties.List != null && properties.List.RootFolder != null && properties.List.RootFolder.Url != null && properties.Web != null)
		{
			string pagesListName = PublishingWeb.GetPagesListName(properties.Web);
			if (properties.List.RootFolder.Url.StartsWith(pagesListName, StringComparison.Ordinal) && properties.ListItem != null && !string.IsNullOrEmpty(properties.BeforeUrl) && (properties.BeforeUrl.ToUpperInvariant().Contains("/" + SmallBusinessWebsiteFeature.BlogPageNameUppercase) || properties.BeforeUrl.ToUpperInvariant().Contains("/" + SmallBusinessWebsiteFeature.PostsPageNameUppercase) || properties.BeforeUrl.ToUpperInvariant().Contains("/" + SmallBusinessWebsiteFeature.PostPageNameUppercase) || properties.BeforeUrl.ToUpperInvariant().Contains("/" + SmallBusinessWebsiteFeature.ArchivesPageNameUppercase)))
			{
				ULS.SendTraceTag(4802498u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "SmallBusinessWebsiteEventReceiver: the page is a blog page, the deletion will be blocked on web {0}", properties.Web.Url);
				return true;
			}
		}
		return false;
	}
}
