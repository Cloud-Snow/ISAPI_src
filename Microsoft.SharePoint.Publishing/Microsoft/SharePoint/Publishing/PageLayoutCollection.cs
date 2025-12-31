using System;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Creates a collection of PageLayout objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PageLayoutCollection : QueryBasedCollection<PageLayout>
{
	private SPFolder previewImageFolder;

	private SPFolder masterGalleryFolder;

	private SPDocumentLibrary layoutsDocumentLibrary;

	private SPSite site;

	/// <summary>Gets the SPDocumentLibrary where the PageLayout objects in this PageLayoutCollection are stored.</summary>
	/// <returns>An SPDocumentLibrary object.</returns>
	public SPDocumentLibrary LayoutsDocumentLibrary
	{
		get
		{
			if (layoutsDocumentLibrary == null)
			{
				layoutsDocumentLibrary = Site.RootWeb.GetCatalog(SPListTemplateType.MasterPageCatalog) as SPDocumentLibrary;
			}
			return layoutsDocumentLibrary;
		}
	}

	/// <summary>Gets or sets the name of the folder that contains the master page gallery.</summary>
	/// <returns>An SPFolder object.</returns>
	protected SPFolder MasterGalleryFolder
	{
		get
		{
			if (masterGalleryFolder == null)
			{
				masterGalleryFolder = Site.RootWeb.GetCatalog(SPListTemplateType.MasterPageCatalog).RootFolder;
			}
			return masterGalleryFolder;
		}
		set
		{
			masterGalleryFolder = value;
		}
	}

	/// <summary>Gets or sets the name of the folder that contains preview images.</summary>
	/// <returns>An SPFolder object.</returns>
	protected SPFolder PreviewImageFolder
	{
		get
		{
			if (previewImageFolder == null)
			{
				previewImageFolder = SPFolderHierarchy.GetSubFolder(MasterGalleryFolder, "Preview Images", fEnsure: false);
			}
			return previewImageFolder;
		}
	}

	/// <summary>Gets the default file name extension for PageLayout objects.</summary>
	/// <returns>A String that represents the default file name extension.</returns>
	protected virtual string FileExtension => ".aspx";

	/// <summary>Gets the name of the site.</summary>
	/// <returns>An SPSite object.</returns>
	protected SPSite Site => site;

	private PageLayoutCollection()
	{
	}

	internal PageLayoutCollection(SPList list, SPQuery query)
		: base(list, query)
	{
		site = list.Lists.Web.Site;
	}

	/// <summary>Determines whether a PageLayout object with a specific name exists in the specified SPFolder object.</summary>
	/// <returns>true if a PageLayout with a specific name is found within the specified SPFolder; otherwise, false.</returns>
	/// <param name="pageLayoutName">Name of the PageLayout to search for.</param>
	/// <param name="folder">SPFolder to search within for the PageLayout.</param>
	/// <exception cref="T:System.ArgumentNullException">Indicates that one of the input parameters is null.</exception>
	/// <exception cref="T:System.UnauthorizedAccessException">The current user does not have sufficient permissions to perform this action.</exception>
	public bool Contains(string pageLayoutName, SPFolder folder)
	{
		CommonUtilities.ConfirmNotNullOrEmpty(pageLayoutName, "pageLayoutName");
		CommonUtilities.ConfirmNotNull(folder, "folder");
		try
		{
			ULS.SendTraceTag(913323321u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "BaseLayoutCollection.Contains({0}, {1})", pageLayoutName, folder.ServerRelativeUrl);
			string layoutFileName = GetLayoutFileName(pageLayoutName);
			ContentIterator.GetFileInFolder(folder, layoutFileName);
		}
		catch (ArgumentException)
		{
			return false;
		}
		return true;
	}

	/// <summary>Removes a PageLayout object from a given SPFolder object.</summary>
	/// <param name="pageLayoutName">Name of the PageLayout without a file name extension.</param>
	/// <param name="folder">SPFolder that contains the given PageLayout.</param>
	/// <exception cref="T:System.UnauthorizedAccessException">The current user does not have sufficient permissions to perform this action.</exception>
	/// <exception cref="T:System.ArgumentNullException">Indicates that one of the input parameters is null.</exception>
	public void Delete(string pageLayoutName, SPFolder folder)
	{
		CommonUtilities.ConfirmNotNullOrEmpty(pageLayoutName, "pageLayoutName");
		CommonUtilities.ConfirmNotNull(folder, "folder");
		CommonUtilities.ConfirmNotNull(folder.Files, "folder.Files");
		ULS.SendTraceTag(913323361u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "PageLayoutCollection.Remove({0})", pageLayoutName);
		string layoutFileName = GetLayoutFileName(pageLayoutName);
		SPFile fileInFolder = ContentIterator.GetFileInFolder(folder, layoutFileName);
		fileInFolder.Delete();
	}

	/// <summary>Creates and adds a new PageLayout object.</summary>
	/// <returns>The newly created PageLayout.</returns>
	/// <param name="pageLayoutName">Name of PageLayout.</param>
	/// <param name="associatedContentTypeId">Identifier (ID) of the SPContentType that this PageLayout will be associated with.</param>
	/// <exception cref="T:Microsoft.SharePoint.SPException">
	///   <paramref name="AssociatedContentTypeId" /> must identify a valid SPContentType on the SPSite.RootWeb site.</exception>
	/// <exception cref="T:System.IO.PathTooLongException">The specified file or folder name is too long. The URL path for all files and folders must be 260 characters or less (and no more than 128 characters for any single file or folder name in the URL). Please type a shorter file or folder name.</exception>
	/// <exception cref="T:Microsoft.SharePoint.SPException">The file with the name "%1" already exists. It was last modified by "%2" on "%3".</exception>
	/// <exception cref="T:Microsoft.SharePoint.SPException">The File or folder name "%1" contains characters that are not permitted. Please use a different name.</exception>
	/// <exception cref="T:System.ArgumentNullException">Indicates that one of the input parameters is null.</exception>
	/// <exception cref="T:System.UnauthorizedAccessException">The current user does not have sufficient permissions to perform this action.</exception>
	/// <exception cref="T:System.IO.FileLoadException">Indicates that another file with the same name already exists.</exception>
	/// <exception cref="T:System.IO.DirectoryNotFoundException">Indicates a problem with the <paramref name="pageLayoutName" /> parameter.</exception>
	public PageLayout Add(string pageLayoutName, SPContentTypeId associatedContentTypeId)
	{
		return Add(pageLayoutName, associatedContentTypeId, null);
	}

	/// <summary>Creates and adds a new PageLayout object.</summary>
	/// <returns>The newly created PageLayout object.</returns>
	/// <param name="pageLayoutName">Name of PageLayout.</param>
	/// <param name="associatedContentTypeId">The identifier (ID) of the SPContentType that this PageLayout will be associated with.</param>
	/// <param name="pageMarkup">ASPX markup for the page layout, or null to indicate that markup from the template page layout should be used.</param>
	/// <exception cref="T:Microsoft.SharePoint.SPException">
	///   <paramref name="AssociatedContentTypeId" /> must identify a valid SPContentType on the SPSite.RootWeb site.</exception>
	/// <exception cref="T:System.IO.PathTooLongException">The specified file or folder name is too long. The URL path for all files and folders must be 260 characters or less (and no more than 128 characters for any single file or folder name in the URL). Please type a shorter file or folder name.</exception>
	/// <exception cref="T:Microsoft.SharePoint.SPException">The file with the name "%1" already exists. It was last modified by "%2" on "%3".</exception>
	/// <exception cref="T:Microsoft.SharePoint.SPException">The File or folder name "%1" contains characters that are not permitted. Please use a different name.</exception>
	/// <exception cref="T:System.ArgumentNullException">Indicates that one of the input parameters is null.</exception>
	/// <exception cref="T:System.UnauthorizedAccessException">Current user does not have sufficient permissions to perform this action.</exception>
	/// <exception cref="T:System.IO.FileLoadException">Indicates that another file with the same name already exists.</exception>
	/// <exception cref="T:System.IO.DirectoryNotFoundException">Indicates a problem with the <paramref name="pageLayoutName" /> parameter.</exception>
	public PageLayout Add(string pageLayoutName, SPContentTypeId associatedContentTypeId, string pageMarkup)
	{
		return Add(pageLayoutName, associatedContentTypeId, pageMarkup, string.Empty, MasterGalleryFolder);
	}

	/// <summary>Creates an array of the PageLayout objects in this PageLayoutCollection object.</summary>
	/// <returns>An array of the PageLayout objects in this PageLayoutCollection.</returns>
	public PageLayout[] ToArray()
	{
		PageLayout[] array = new PageLayout[base.Count];
		CopyTo(array, 0);
		return array;
	}

	internal PageLayout Add(string pageLayoutName, SPContentTypeId associatedContentTypeId, string pageMarkup, string associatedVariations, SPFolder folder)
	{
		CommonUtilities.ConfirmNotNullOrEmpty(pageLayoutName, "pageLayoutName");
		CommonUtilities.ConfirmNotNull(folder, "folder");
		ULS.SendTraceTag(942831989u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "PageLayoutCollection.Add({0})", pageLayoutName);
		GetLayoutFileNameWithOutExtension(pageLayoutName, out var masterFileNameWithoutExtension);
		masterFileNameWithoutExtension = GetLayoutFileName(masterFileNameWithoutExtension);
		SPFile sPFile;
		if (pageMarkup != null)
		{
			UTF8Encoding uTF8Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true);
			byte[] bytes = uTF8Encoding.GetBytes(pageMarkup);
			sPFile = folder.Files.Add(masterFileNameWithoutExtension, bytes);
		}
		else
		{
			SPFile file = Site.RootWeb.GetFile("_catalogs/masterpage/PageLayoutTemplate.aspx");
			string text = folder.Url + "/" + masterFileNameWithoutExtension;
			file.CopyTo(text, bOverWrite: false);
			sPFile = Site.RootWeb.GetFile(text);
			sPFile.CheckOut();
		}
		SPListItem item = sPFile.Item;
		item[FieldId.Hidden] = false;
		item[FieldId.Title] = masterFileNameWithoutExtension;
		item[FieldId.ContentType] = CommonUtilities.GetContentType(Site.RootWeb, ContentTypeId.PageLayout).Name;
		item[FieldId.AssociatedContentType] = new ContentTypeIdFieldValue(CommonUtilities.GetContentType(Site.RootWeb, associatedContentTypeId));
		item[FieldId.AssociatedVariations] = associatedVariations;
		item.Update();
		return new PageLayout(item);
	}

	internal bool GetLayoutFileNameWithOutExtension(string masterFileNameWithExtension, out string masterFileNameWithoutExtension)
	{
		return CommonUtilities.GetFileNameWithOutExtension(masterFileNameWithExtension, FileExtension, out masterFileNameWithoutExtension);
	}

	internal override PageLayout CreateItemInstance(object itemToWrap)
	{
		return new PageLayout((SPListItem)itemToWrap);
	}

	/// <summary>Returns the file name with the default page layout file name extension appended.</summary>
	/// <returns>A string that contains the file name with the default page layout file name extension appended.</returns>
	/// <param name="nameWithNoExtention">A string that contains the page layout file name without an extension.</param>
	protected string GetLayoutFileName(string nameWithNoExtention)
	{
		return nameWithNoExtention + FileExtension;
	}
}
