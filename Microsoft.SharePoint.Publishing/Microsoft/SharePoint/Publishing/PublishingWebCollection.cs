using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> objects.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PublishingWebCollection : CollectionBase
{
	private uint defaultLanguagedID;

	/// <summary>Uses a zero-based integer index to get a <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> object from this <see cref="T:Microsoft.SharePoint.Publishing.PublishingWebCollection" /> object.</summary>
	/// <returns>The PublishingWeb object to which the specified <paramref name="index" /> parameter refers.</returns>
	/// <param name="index">A zero-based integer index used to retrieve a PublishingWeb object.</param>
	/// <exception cref="System.ArgumentOutOfRangeException">
	///   <paramref name="Index" /> is less than zero or greater than or equal to Count.</exception>
	public PublishingWeb this[int index] => PublishingWeb.GetPublishingWeb((base.InternalCollection as SPWebCollection)[index]);

	/// <summary>Gets a <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> object from this <see cref="T:Microsoft.SharePoint.Publishing.PublishingWebCollection" /> object using a string index.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> object with the specific name or null (Nothing in Visual Basic) if no such object exists.</returns>
	/// <param name="index">
	///   <see cref="P:Microsoft.SharePoint.Publishing.PublishingWeb.Name" /> property of the PublishingWeb to retrieve.</param>
	/// <exception cref="System.ArgumentOutOfRangeException">
	///   <paramref name="index" /> parameter is invalid.</exception>
	public PublishingWeb this[string index]
	{
		get
		{
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb((base.InternalCollection as SPWebCollection)[index]);
			if (!publishingWeb.Web.Exists)
			{
				throw new ArgumentOutOfRangeException("index");
			}
			return publishingWeb;
		}
	}

	internal PublishingWebCollection(SPWebCollection webs, uint parentWebLanguageID)
		: base(webs)
	{
		defaultLanguagedID = parentWebLanguageID;
	}

	/// <summary>Creates a child <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> object in the parent <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> object of this collection.</summary>
	/// <returns>A child <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> object in the parent <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> object of this collection.</returns>
	/// <param name="newPublishingWebUrl">
	///   <see cref="P:Microsoft.SharePoint.Publishing.PublishingWeb.Name" /> property for the <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> object to be created. This parameter maps directly to the syntax for the <see cref="T:Microsoft.SharePoint.SPWebCollection.Add(System.String)" /> object. The URL should not have a leading slash. The URL string should be site-relative.</param>
	/// <exception cref="System.ArgumentNullException">The<paramref name=" newPublishingWebUrl" /> parameter must not be null or empty.</exception>
	public PublishingWeb Add(string newPublishingWebUrl)
	{
		CommonUtilities.ConfirmNotNullOrEmpty(newPublishingWebUrl, "newPublishingWebUrl");
		MarkAsModified();
		newPublishingWebUrl = newPublishingWebUrl.Trim();
		if (string.IsNullOrEmpty(newPublishingWebUrl))
		{
			throw new ArgumentException(Resources.GetString("ErrorInvalidAreaUrl"), "newPublishingWebUrl");
		}
		return addPublishingWeb(newPublishingWebUrl, newPublishingWebUrl, defaultLanguagedID, "CMSPUBLISHING#0");
	}

	/// <summary>Creates a child <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> object based on the specified Web template.</summary>
	/// <returns>A child <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> object based on the specified Web template. </returns>
	/// <param name="newPublishingWebUrl">The <see cref="P:Microsoft.SharePoint.Publishing.PublishingWeb.Name" /> property for the new <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> object that is to be created. The property maps directly to the syntax for the <see cref="M:Microsoft.SharePoint.SPWebCollection.Add" /> method. The URL should not have a leading slash. The URL string should be site-relative.</param>
	/// <param name="languageId">An unsigned 32-bit integer that specifies the locale ID.</param>
	/// <param name="webTemplateName">Represents the site definition.</param>
	/// <exception cref="System.ArgumentNullException">The parameter cannot accept a null value.</exception>
	public PublishingWeb Add(string newPublishingWebUrl, uint languageId, string webTemplateName)
	{
		return Add(newPublishingWebUrl, newPublishingWebUrl, languageId, webTemplateName);
	}

	internal PublishingWeb Add(string newPublishingWebUrl, string newPublishingWebTitle, uint languageId, string webTemplateName)
	{
		CommonUtilities.ConfirmNotNullOrEmpty(newPublishingWebUrl, "newPublishingWebUrl");
		CommonUtilities.ConfirmNotNullOrEmpty(webTemplateName, "webTemplateName");
		MarkAsModified();
		newPublishingWebUrl = newPublishingWebUrl.Trim();
		if (string.IsNullOrEmpty(newPublishingWebUrl))
		{
			throw new ArgumentException(Resources.GetString("ErrorInvalidAreaUrl"), "newPublishingWebUrl");
		}
		webTemplateName = webTemplateName.Trim();
		if (string.IsNullOrEmpty(webTemplateName))
		{
			throw new ArgumentException(Resources.GetString("ErrorInvalidWebTemplateName"), "webTemplateName");
		}
		if (newPublishingWebTitle == null)
		{
			newPublishingWebTitle = string.Empty;
		}
		return addPublishingWeb(newPublishingWebUrl, newPublishingWebTitle, languageId, webTemplateName);
	}

	/// <summary>Deletes a <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> object with the given URL from the parent <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" />object of this collection.</summary>
	/// <param name="url">Represents the site-relative URL to the <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> object.</param>
	/// <exception cref="System.ArgumentNullException">The<paramref name=" url" /> parameter cannot be null or empty.</exception>
	public void Delete(string url)
	{
		CommonUtilities.ConfirmNotNullOrEmptyString(url, "url");
		MarkAsModified();
		(base.InternalCollection as SPWebCollection).Delete(url);
	}

	internal override object GetItem(int index)
	{
		return this[index];
	}

	private PublishingWeb addPublishingWeb(string newAreaUrl, string newAreaTitle, uint languageId, string webTemplateName)
	{
		ULS.SendTraceTag(913275498u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "PublishingWebCollection.Add started for PublishingWeb '{0}'", newAreaUrl);
		bool allowUnsafeUpdates = false;
		string uriString = string.Empty;
		SPSite site;
		using (SPWeb sPWeb = (base.InternalCollection as SPWebCollection).Add(newAreaUrl, newAreaTitle, null, languageId, webTemplateName, useUniquePermissions: false, bConvertIfThere: false))
		{
			site = sPWeb.Site;
			allowUnsafeUpdates = sPWeb.AllowUnsafeUpdates;
			uriString = sPWeb.Url;
		}
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(new Uri(uriString, UriKind.Absolute), site);
		publishingWeb.Web.AllowUnsafeUpdates = allowUnsafeUpdates;
		PublishingWeb.SetPublishingWebDefaults(publishingWeb);
		ULS.SendTraceTag(913275499u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "PublishingWebCollection.Add completed for PublishingWeb '{0}'", newAreaUrl);
		return publishingWeb;
	}
}
