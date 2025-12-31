using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Publishing.PublishingPage" /> objects.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PublishingPageCollection : QueryBasedCollection<PublishingPage>
{
	private const string TransformerIdParam = "transformerId";

	private PublishingWeb pubWeb;

	private SPFolder folder;

	public PublishingWeb PubWeb => pubWeb;

	internal override PublishingPage CreateItemInstance(object itemToWrap)
	{
		return new PublishingPage((SPListItem)itemToWrap, base.IsQueryInUtc);
	}

	internal PublishingPageCollection(SPList list, SPQuery query)
		: base(list, query)
	{
		pubWeb = PublishingWeb.GetPublishingWeb(list.ParentWeb);
		if (query.Folder != null)
		{
			folder = query.Folder;
		}
		else
		{
			folder = pubWeb.PagesList.RootFolder;
		}
	}

	/// <summary>Creates a new <see cref="T:Microsoft.SharePoint.Publishing.PublishingPage" /> in the PublishingPageCollection of the <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> by converting a source document.</summary>
	/// <returns>The newly created PublishingPage.</returns>
	/// <param name="newPageName">Name of the new PublishingPage.</param>
	/// <param name="fileToConvert">File to convert to get the page content.</param>
	/// <param name="transformerId">Document transformer ID to use for the conversion.</param>
	/// <param name="priority">
	///   <see cref="T:Microsoft.SharePoint.Publishing.PageConversionPriority" /> enumeration for the conversion. </param>
	/// <exception cref="T:Microsoft.SharePoint.Publishing.DocumentToPublishingPageConversionException">If the conversion fails or encounters problems that cause the converter to throw. For example, this exception appears when embedded images get dropped. This exception should always be caught by the caller.If the PublishingPage member of the thrown exception is not null, the issue that causes the exception is a converter warning, and the page can be used with the caveat that it may have potentially significant fidelity issues, depending on the converter warning.</exception>
	[Obsolete("This member is obsolete - use the specialized Office services instead", false)]
	public PublishingPage Add(string newPageName, SPFile fileToConvert, Guid transformerId, PageConversionPriority priority)
	{
		MarkAsModified();
		return pubWeb.AddPublishingPage(newPageName, fileToConvert, transformerId, priority, folder);
	}

	/// <summary>Creates a new <see cref="T:Microsoft.SharePoint.Publishing.PublishingPage" /> in the PublishingPageCollection of the <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> b by converting a source document according to the settings that are passed.</summary>
	/// <returns>The newly created PublishingPage.</returns>
	/// <param name="newPageName">Name of the new PublishingPage.</param>
	/// <param name="fileToConvert">File to convert to get the page content.</param>
	/// <param name="transformerId">Document transformer ID to use for the conversion.</param>
	/// <param name="configXml">Settings to use for the conversion.</param>
	/// <param name="priority">Priority level for the conversion. 0 indicates that the conversion happens immediately.</param>
	/// <exception cref="T:Microsoft.SharePoint.Publishing.DocumentToPublishingPageConversionException">If the conversion fails or encounters problems that cause the converter to issue a warning, such as when embedded images get dropped, it throws this exception. This exception should always be caught by the caller.If the PublishingPage member of this exception is not null, the issue that caused the exception is a converter warning. The page can be used with the caveat that it has potentially significant fidelity issues, depending on the converter warning.</exception>
	[Obsolete("This member is obsolete - use the specialized Office services instead", false)]
	public PublishingPage Add(string newPageName, SPFile fileToConvert, Guid transformerId, string configXml, PageConversionPriority priority)
	{
		MarkAsModified();
		return pubWeb.AddPublishingPage(newPageName, fileToConvert, transformerId, configXml, priority, folder);
	}

	internal SPContentTypeId AddPageLayoutOnListIfNeeded(PageLayout layout)
	{
		return pubWeb.AddPageLayoutOnListIfNeeded(layout);
	}

	/// <summary>Creates a new <see cref="T:Microsoft.SharePoint.Publishing.PublishingPage" /> in the PublishingPageCollection of the <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> object.</summary>
	/// <returns>The newly created PublishingPage.</returns>
	/// <param name="name">URL name of the new <see cref="T:Microsoft.SharePoint.Publishing.PublishingPage" />.</param>
	/// <param name="layout">
	///   <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> instance that is used to render the new <see cref="T:Microsoft.SharePoint.Publishing.PublishingPage" />.</param>
	/// <exception cref="System.ArgumentException">Invalid value. The value cannot be an empty string.</exception>
	/// <exception cref="System.ArgumentException">Extension that is not valid for <see cref="T:Microsoft.SharePoint.Publishing.PublishingPage" /> URL name. PublishingPage URL names must have the file name extension .aspx.</exception>
	/// <exception cref="System.IO.PathTooLongException">Specified file or folder name is too long. The URL path for all files and folders must be 260 characters or fewer (and no more than 128 characters for any single file or folder name in the URL). Type a shorter file or folder name.</exception>
	/// <exception cref="Microsoft.SharePoint.SPException">File with the name x already exists. It was last modified by y on z.</exception>
	/// <exception cref="Microsoft.SharePoint.SPException">File or folder name x contains characters that are not permitted. Use a different name.</exception>
	/// <exception cref="System.ArgumentNullException">One of the input parameters is null.</exception>
	/// <exception cref="System.UnauthorizedAccessException">Current user does not have sufficient permissions to perform this action.</exception>
	/// <exception cref="System.IO.FileLoadException">Another file with the same name already exists.</exception>
	/// <exception cref="System.IO.DirectoryNotFoundException">There is a problem with the <paramref name="name" /> parameter.</exception>
	public PublishingPage Add(string name, PageLayout layout)
	{
		MarkAsModified();
		return pubWeb.AddPublishingPage(name, layout, folder);
	}
}
