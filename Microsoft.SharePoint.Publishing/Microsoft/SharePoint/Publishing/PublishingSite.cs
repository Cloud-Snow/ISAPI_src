using System;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Publishing.Design;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Mobile;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Provides publishing behavior for an <see cref="T:Microsoft.SharePoint.SPSite" /> object that supports publishing.</summary>
[ClientCallableType(ServerTypeId = "8A896237-0D29-4A38-A399-C8FDE4B09D80", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PublishingSite
{
	private const string PageLayoutViewFields = "<FieldRef Name='ID'/><FieldRef Name='Title'/><FieldRef Name='FileRef'/><FieldRef Name='FileDirRef'/><FieldRef Name='FileLeafRef'/><FieldRef Name='FSObjType'/><FieldRef Name='ContentTypeId'/><FieldRef Name='AnonymousCacheProfile'/><FieldRef Name='PublishingAssociatedContentType'/><FieldRef Name='PublishingAssociatedVariations'/><FieldRef Name='AuthenticatedCacheProfile'/><FieldRef Name='Author'/><FieldRef Name='Created'/><FieldRef Name='MasterPageDescription'/><FieldRef Name='PublishingPreviewImage'/><FieldRef Name='Title'/><FieldRef Name='ScopeId' />";

	private SPSite site;

	private SPContentTypeCollection contentTypes;

	private PageLayoutCollection pageLayoutCollection;

	private DeviceChannelCollection mobileChannelCollection;

	private SPDocumentLibrary layoutsDocumentLibrary;

	private SPDocumentLibrary siteCollectionImagesLibrary;

	private SPDocumentLibrary siteCollectionDocumentsLibrary;

	private SPList publishedLinksList;

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.SPSite" /> object that is wrapped by this <see cref="T:Microsoft.SharePoint.Publishing.PublishingSite" /> instance.</summary>
	/// <returns>The SPSite that is wrapped by this PublishingSite instance.</returns>
	public SPSite Site => site;

	/// <summary>Gets the root <see cref="T:Microsoft.SharePoint.SPWeb" /> of this <see cref="T:Microsoft.SharePoint.Publishing.PublishingSite" /> object.</summary>
	/// <returns>The root SPWeb of this PublishingSite object.</returns>
	public SPWeb RootWeb => Site.RootWeb;

	/// <summary>Gets the collection of <see cref="T:Microsoft.SharePoint.SPWeb.SPContentType" /> objects from the <see cref="T:Microsoft.SharePoint.SPSite.RootWeb" /> property.</summary>
	/// <returns>The collection of SPContentType objects from the RootWeb property.</returns>
	public SPContentTypeCollection ContentTypes
	{
		get
		{
			if (contentTypes == null)
			{
				contentTypes = RootWeb.ContentTypes;
			}
			return contentTypes;
		}
	}

	/// <summary>Gets a collection of non-obsolete <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> objects from the master page gallery of the <see cref="P:Microsoft.SharePoint.SPSite.RootWeb" /> property.</summary>
	/// <returns>A collection of PageLayout objects from the master page gallery of the RootWeb property.</returns>
	public PageLayoutCollection PageLayouts
	{
		get
		{
			if (pageLayoutCollection == null)
			{
				pageLayoutCollection = GetPageLayouts(excludeObsolete: true);
			}
			return pageLayoutCollection;
		}
	}

	internal DeviceChannelCollection DeviceChannels
	{
		get
		{
			if (Site.CompatibilityLevel < 15)
			{
				ULS.SendTraceTag(1880261u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Invalid site compatibility level for publishing mobile feature. This feature can be used on sites with compatibility level at least 15. Site: '{0}', Compatibility Level: {1}.", Site.ServerRelativeUrl, Site.CompatibilityLevel);
			}
			else if (mobileChannelCollection == null)
			{
				mobileChannelCollection = new DeviceChannelCollection(Microsoft.SharePoint.Publishing.Mobile.Utilities.GetMobileChannelsList(RootWeb));
			}
			return mobileChannelCollection;
		}
	}

	public SPDocumentLibrary SiteCollectionImagesLibrary
	{
		get
		{
			if (siteCollectionImagesLibrary == null)
			{
				PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(RootWeb);
				siteCollectionImagesLibrary = (SPDocumentLibrary)publishingWeb.GetPublishingListWithCleanup(PublishingWeb.PublishingListType.SiteCollectionImages);
			}
			return siteCollectionImagesLibrary;
		}
	}

	public SPDocumentLibrary SiteCollectionDocumentsLibrary
	{
		get
		{
			if (siteCollectionDocumentsLibrary == null)
			{
				PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(RootWeb);
				siteCollectionDocumentsLibrary = (SPDocumentLibrary)publishingWeb.GetPublishingListWithCleanup(PublishingWeb.PublishingListType.SiteCollectionDocuments);
			}
			return siteCollectionDocumentsLibrary;
		}
	}

	public SPList PublishedLinksList
	{
		get
		{
			if (publishedLinksList == null)
			{
				PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(RootWeb);
				publishedLinksList = publishingWeb.GetPublishingListWithCleanup(PublishingWeb.PublishingListType.PublishedLinks);
			}
			return publishedLinksList;
		}
	}

	internal SPDocumentLibrary LayoutsDocumentLibrary
	{
		get
		{
			if (layoutsDocumentLibrary == null)
			{
				layoutsDocumentLibrary = Site.RootWeb.GetCatalog(SPListTemplateType.MasterPageCatalog) as SPDocumentLibrary;
				if (layoutsDocumentLibrary == null)
				{
					SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
				}
			}
			return layoutsDocumentLibrary;
		}
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Publishing.PublishingSite" /> object that wraps the given <see cref="T:Microsoft.SharePoint.SPSite" /> object.</summary>
	/// <param name="site">The SPSite to retrieve a PublishingSite wrapper for.</param>
	public PublishingSite(SPSite site)
	{
		this.site = site;
	}

	/// <summary>Gets a collection of <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> objects from the master page gallery of the <see cref="P:Microsoft.SharePoint.SPWeb.RootWeb" /> property.</summary>
	/// <returns>A collection of PageLayout objects from the master page gallery of the RootWeb property.</returns>
	/// <param name="excludeObsolete">Boolean flag that indicates whether to exclude PageLayout objects that are marked as hidden.</param>
	public PageLayoutCollection GetPageLayouts(bool excludeObsolete)
	{
		SPContentType sPContentType = CommonUtilities.FindContentTypeOnList(LayoutsDocumentLibrary.ContentTypes, ContentTypeId.PageLayout);
		StringBuilder stringBuilder = new StringBuilder("<Where><And>");
		QueryBuilderHelper.AddToQuery(stringBuilder, excludeObsolete, sPContentType.Id.ToString());
		QueryBuilderHelper.AddMatchFileExtensionToQuery(stringBuilder, "aspx");
		stringBuilder.Append("</And></Where>");
		QueryBuilderHelper.AddOrderByDirAndTitle(stringBuilder);
		return GetPageLayouts(stringBuilder.ToString());
	}

	/// <summary>Gets a collection of <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> objects from the master page gallery of the <see cref="P:Microsoft.SharePoint.SPWeb.RootWeb" /> property that has a <see cref="P:Microsoft.SharePoint.Publishing.PageLayout.AssociatedContentType" /> property that matches a specific <see cref="T:Microsoft.SharePoint.SPContentType" /> object.</summary>
	/// <returns>A collection of PageLayout objects from the master page gallery of the RootWeb property that have an AssociatedContentType property that matches a specific SPContentType object.</returns>
	/// <param name="associatedContentType">SPContentType object to match against the AssociatedContentType property values of the PageLayout objects returned in the collection.</param>
	/// <param name="excludeObsolete">Boolean flag that indicates whether to exclude PageLayout objects that are marked as hidden.</param>
	/// <exception cref="T:System.ArgumentNullException">Indicates that the <paramref name="associatedContentType" /> parameter is null, which is not valid.</exception>
	public PageLayoutCollection GetPageLayouts(SPContentType associatedContentType, bool excludeObsolete)
	{
		CommonUtilities.ConfirmNotNull(associatedContentType, "associatedContentType");
		SPContentType sPContentType = CommonUtilities.FindContentTypeOnList(LayoutsDocumentLibrary.ContentTypes, ContentTypeId.PageLayout);
		StringBuilder stringBuilder = new StringBuilder("<Where><And>");
		QueryBuilderHelper.AddExcludeFolderToQuery(stringBuilder);
		stringBuilder.Append("<And>");
		QueryBuilderHelper.AddToQuery(stringBuilder, excludeObsolete, sPContentType.Id.ToString());
		stringBuilder.Append("<And>");
		QueryBuilderHelper.AddMatchAssociatedContenTypeToQuery(stringBuilder, associatedContentType);
		QueryBuilderHelper.AddMatchFileExtensionToQuery(stringBuilder, "aspx");
		stringBuilder.Append("</And></And></And></Where>");
		QueryBuilderHelper.AddOrderByDirAndTitle(stringBuilder);
		return GetPageLayouts(stringBuilder.ToString());
	}

	/// <summary>Checks the <see cref="T:Microsoft.SharePoint.SPSite" /> object to determine whether it is also a <see cref="T:Microsoft.SharePoint.Publishing.PublishingSite" /> object.</summary>
	/// <returns>Set to true if the PublishingResources feature has been activated for the SPSite object; otherwise, set to false.</returns>
	/// <param name="site">The site to be validated.</param>
	/// <exception cref="T:System.ArgumentNullException">SPSite cannot be null.</exception>
	public static bool IsPublishingSite(SPSite site)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		CommonUtilities.ConfirmNotNull(site.Features, "site.Features");
		SPFeature sPFeature = null;
		sPFeature = site.Features[FeatureIds.PublishingResources];
		return null != sPFeature;
	}

	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public static void CreatePageLayout(PageLayoutCreationInformation parameters)
	{
		CommonUtilities.ConfirmNotNull(parameters, "parameters");
		CommonUtilities.ConfirmNotNull(parameters.Web, "Web");
		CommonUtilities.ConfirmNotNull(parameters.MasterPageUrl, "MasterPageUrl");
		CommonUtilities.ConfirmNotNull(parameters.NewPageLayoutEditablePath, "NewPageLayoutEditablePath");
		CommonUtilities.ConfirmNotNull(parameters.NewPageLayoutNameWithoutExtension, "NewPageLayoutNameWithoutExtension");
		CommonUtilities.ConfirmNotNull(parameters.AssociatedContentTypeId, "AssociatedContentTypeId");
		SPContentTypeId associatedContentTypeId = new SPContentTypeId(parameters.AssociatedContentTypeId);
		SPListItem editableListItem = AssociatedFile.GetEditableListItem(parameters.Web, parameters.MasterPageUrl);
		DesignFile designFile = (DesignFile)DesignUtilities.GetFileWithStatus(parameters.Web, editableListItem);
		designFile.CreatePageLayout(parameters.NewPageLayoutEditablePath, parameters.NewPageLayoutNameWithoutExtension, associatedContentTypeId, parameters.AssociatedCatalog, parameters.IsCategoryLayout);
	}

	internal MasterPageCollection GetMasterPageLayouts(bool excludeObsolete)
	{
		return GetMasterPageLayouts(excludeObsolete, -1, includeOnlyPublishedItems: false);
	}

	internal MasterPageCollection GetMasterPageLayouts(bool excludeObsolete, int uiVersion, bool includeOnlyPublishedItems)
	{
		StringBuilder stringBuilder = new StringBuilder("<Where><And>");
		QueryBuilderHelper.AddExcludeFolderToQuery(stringBuilder);
		if (excludeObsolete)
		{
			stringBuilder.Append("<And>");
			QueryBuilderHelper.AddExcludeObsoleteToQuery(stringBuilder);
		}
		if (uiVersion >= 3)
		{
			stringBuilder.Append("<And>");
			QueryBuilderHelper.AddCompareUIVersionToQuery(stringBuilder, uiVersion);
		}
		if (includeOnlyPublishedItems)
		{
			stringBuilder.Append("<And>");
			QueryBuilderHelper.AddIncludeOnlyEverPublishedItemsToQuery(stringBuilder);
		}
		QueryBuilderHelper.AddMatchFileExtensionToQuery(stringBuilder, "master");
		if (includeOnlyPublishedItems)
		{
			stringBuilder.Append("</And>");
		}
		if (uiVersion >= 3)
		{
			stringBuilder.Append("</And>");
		}
		if (excludeObsolete)
		{
			stringBuilder.Append("</And>");
		}
		stringBuilder.Append("</And></Where>");
		QueryBuilderHelper.AddOrderByDirAndTitle(stringBuilder);
		return GetMasterPageLayouts(stringBuilder.ToString());
	}

	private PageLayoutCollection GetPageLayouts(string queryString)
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.ViewAttributes = "Scope=\"Recursive\"";
		sPQuery.RowLimit = 0u;
		sPQuery.Query = queryString;
		sPQuery.ViewFields = "<FieldRef Name='ID'/><FieldRef Name='Title'/><FieldRef Name='FileRef'/><FieldRef Name='FileDirRef'/><FieldRef Name='FileLeafRef'/><FieldRef Name='FSObjType'/><FieldRef Name='ContentTypeId'/><FieldRef Name='AnonymousCacheProfile'/><FieldRef Name='PublishingAssociatedContentType'/><FieldRef Name='PublishingAssociatedVariations'/><FieldRef Name='AuthenticatedCacheProfile'/><FieldRef Name='Author'/><FieldRef Name='Created'/><FieldRef Name='MasterPageDescription'/><FieldRef Name='PublishingPreviewImage'/><FieldRef Name='Title'/><FieldRef Name='ScopeId' />";
		return new PageLayoutCollection(LayoutsDocumentLibrary, sPQuery);
	}

	private MasterPageCollection GetMasterPageLayouts(string queryString)
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.ViewAttributes = "Scope=\"Recursive\"";
		sPQuery.RowLimit = 0u;
		sPQuery.Query = queryString;
		return new MasterPageCollection(LayoutsDocumentLibrary, sPQuery);
	}
}
