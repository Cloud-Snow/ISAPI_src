using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Represents a Microsoft SharePoint Server 2010 page layout. This class cannot be inherited.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PageLayout
{
	private static readonly string[] MasterExtensions = new string[3] { ".html", ".htm", ".master" };

	private string serverRelativeUrl;

	internal SPListItem baseListItem;

	/// <summary>Gets the server-relative URL of this <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> object.</summary>
	/// <returns>The server-relative URL of this <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> object.</returns>
	public string ServerRelativeUrl
	{
		get
		{
			if (serverRelativeUrl == null)
			{
				serverRelativeUrl = ListItem.File.ServerRelativeUrl;
			}
			return serverRelativeUrl;
		}
	}

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.SPFolder" /> object in which this <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> object is located.</summary>
	/// <returns>The folder in which this <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> object is located.</returns>
	public SPFolder Folder => ListItem.Folder;

	/// <summary>Gets the name of this <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> object.</summary>
	/// <returns>The URL name for this <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" />.</returns>
	/// <exception cref="T:System.UnauthorizedAccessException">The current user does not have sufficient permissions to perform this action.</exception>
	public string Name
	{
		get
		{
			return ListItem.Name;
		}
		set
		{
			ListItem[SPBuiltInFieldId.Name] = value;
		}
	}

	/// <summary>Gets or sets the fully qualified, or absolute, URL of an associated preview image for this PageLayout object.</summary>
	/// <returns>The fully qualified, or absolute, URL of an associated preview image for this PageLayout object.</returns>
	/// <exception cref="T:System.UnauthorizedAccessException">The current user does not have sufficient permissions to perform this action.</exception>
	public string PreviewImageUrl
	{
		get
		{
			return CommonUtilities.GetUrlFieldValue(ListItem, FieldId.PreviewImage);
		}
		set
		{
			ListItem[FieldId.PreviewImage] = value;
		}
	}

	/// <summary>Gets or sets the associated <see cref="T:Microsoft.SharePoint.SPContentType" /> object that is used when creating a <see cref="T:Microsoft.SharePoint.PublishingPage" /> object with this <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> object.</summary>
	/// <returns>The page content type that is associated with this <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> object.</returns>
	public SPContentType AssociatedContentType
	{
		get
		{
			SPContentTypeCollection contentTypes = ListItem.Web.Site.RootWeb.ContentTypes;
			return contentTypes[AssociatedContentTypeId];
		}
		set
		{
			CommonUtilities.ConfirmNotNull(value, "value");
			ContentTypeIdFieldValue value2 = new ContentTypeIdFieldValue(value);
			ListItem[FieldId.AssociatedContentType] = value2;
		}
	}

	internal SPContentTypeId AssociatedContentTypeId
	{
		get
		{
			ContentTypeIdFieldValue contentTypeIdFieldValue = (ContentTypeIdFieldValue)ListItem[FieldId.AssociatedContentType];
			if (contentTypeIdFieldValue == null || contentTypeIdFieldValue.IsEmpty)
			{
				return DefaultAssociatedContentTypeId;
			}
			return contentTypeIdFieldValue.Id;
		}
	}

	internal static SPContentTypeId DefaultAssociatedContentTypeId => ContentTypeId.Page;

	internal string[] AssociatedVariations
	{
		get
		{
			string[] array = null;
			string textFieldValue = CommonUtilities.GetTextFieldValue(ListItem, FieldId.AssociatedVariations);
			if (string.IsNullOrEmpty(textFieldValue))
			{
				array = new string[0];
			}
			else
			{
				array = textFieldValue.Split(',');
				for (int i = 0; i < array.Length; i = checked(i + 1))
				{
					array[i] = array[i].Trim();
				}
			}
			return array;
		}
	}

	/// <summary>Gets the identifier of the anonymous cache profile in the Cache Profiles list.</summary>
	/// <returns>The identifier of the anonymous cache profile in the Cache Profiles list.</returns>
	public int AnonymousCacheProfileId
	{
		get
		{
			SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue(ListItem[FieldId.AnonymousCacheProfile] as string);
			return sPFieldLookupValue.LookupId;
		}
	}

	/// <summary>Gets the identifier of the authenticated cache profile in the Cache Profiles list.</summary>
	/// <returns>The identifier of the authenticated cache profile in the Cache Profiles list.</returns>
	public int AuthenticatedCacheProfileId
	{
		get
		{
			SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue(ListItem[FieldId.AuthenticatedCacheProfile] as string);
			return sPFieldLookupValue.LookupId;
		}
	}

	internal SPFile File => ListItem.File;

	internal string UIDisplayName
	{
		get
		{
			StringBuilder stringBuilder = new StringBuilder();
			string url = ListItem.Url;
			if (ListItem.Web.Site.IsSmallBusinessWebsite() && url.IndexOf("Installed Designs", StringComparison.OrdinalIgnoreCase) != -1)
			{
				stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "{0}/", new object[1] { Resources.GetString("InstalledDesignAssetPackageFriendlyName") }));
			}
			else
			{
				int num = url.LastIndexOf('/');
				int length = ListItem.ParentList.RootFolder.Url.Length;
				if (length < num)
				{
					stringBuilder.Append(checked(url.Substring(length + 1, num - length)));
				}
			}
			if (!string.IsNullOrEmpty(Title))
			{
				stringBuilder.Append(Title);
			}
			else
			{
				stringBuilder.Append(Name);
			}
			SPContentType associatedContentType = AssociatedContentType;
			string text = ((associatedContentType == null) ? Resources.GetString("PlaceHolderDisplayNameForInvalidAssociatedContentType") : associatedContentType.Name);
			return Resources.GetFormattedString("PageLayoutUIDisplayNameFormat", text, stringBuilder.ToString());
		}
	}

	internal string MasterPageUIDisplayName => GetMasterPageUIDisplayName(ListItem);

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.SPListItem" /> object upon which this <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> class is based.</summary>
	/// <returns>The underlying <see cref="T:Microsoft.SharePoint.SPListItem" /> object upon which this class is based.</returns>
	public SPListItem ListItem => baseListItem;

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the user who created this <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> object.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the user who created this <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" />.</returns>
	public SPUser CreatedBy => CommonUtilities.GetUserFieldValue(ListItem, FieldId.CreatedBy);

	/// <summary>Gets the DateTime when this <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> object was created.</summary>
	/// <returns>The DateTime when this <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> was created.</returns>
	public DateTime CreatedDate
	{
		get
		{
			DateTime minValue = DateTime.MinValue;
			return ((DateTime)ListItem[FieldId.CreatedDate]).ToUniversalTime();
		}
	}

	/// <summary>Gets or sets descriptive text for this <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> object.</summary>
	/// <returns>The text describing this <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> object.The Description value can be an empty string. A null value is also treated as an empty string.</returns>
	/// <exception cref="T:System.ArgumentException">A property value that is not valid.</exception>
	/// <exception cref="T:System.UnauthorizedAccessException">The current user does not have sufficient permissions to perform this action.</exception>
	public string Description
	{
		get
		{
			return CommonUtilities.GetTextFieldValue(ListItem, FieldId.Description);
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			ListItem[FieldId.Description] = value;
		}
	}

	/// <summary>Gets or sets the display title for this <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> object.</summary>
	/// <returns>The title to be displayed for this <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> object.Title can be set to an empty string. A null value is saved as an empty string.</returns>
	/// <exception cref="T:System.ArgumentNullException"> .</exception>
	/// <exception cref="T:System.UnauthorizedAccessException">The current user does not have sufficient permissions to perform this action.</exception>
	public string Title
	{
		get
		{
			return CommonUtilities.GetTextFieldValue(ListItem, FieldId.Title);
		}
		set
		{
			SetTextField(value, FieldId.Title);
		}
	}

	/// <summary>Uses the <see cref="T:Microsoft.SharePoint.SPListItem" /> class to construct a <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> list item object in a document library.</summary>
	/// <param name="listItem">The <see cref="T:Microsoft.SharePoint.SPListItem" /> object that is constructed.</param>
	/// <exception cref="T:System.ArgumentNullException">The listItem is null, which is not valid.</exception>
	public PageLayout(SPListItem listItem)
	{
		if (listItem == null)
		{
			throw new ArgumentNullException("listItem");
		}
		baseListItem = listItem;
	}

	/// <summary>Saves changes to this <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> object.</summary>
	/// <exception cref="T:Microsoft.SharePoint.SPException">The update operation failed.</exception>
	public void Update()
	{
		ListItem.Update();
	}

	internal static string GetMasterPageUIDisplayName(SPListItem listItem)
	{
		StringBuilder stringBuilder = new StringBuilder();
		string url = listItem.Url;
		SPSite site = listItem.Web.Site;
		if (site.IsSmallBusinessWebsite() && DesignPackageUtilities.IsAssetPartOfInstalledDesigns(url))
		{
			stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "{0}/", new object[1] { Resources.GetString("InstalledDesignAssetPackageFriendlyName") }));
		}
		else
		{
			int num = url.LastIndexOf('/');
			int length = listItem.ParentList.RootFolder.Url.Length;
			if (length < num)
			{
				stringBuilder.Append(checked(url.Substring(length + 1, num - length)));
			}
		}
		string fileNameWithoutExtension = null;
		CommonUtilities.GetFileNameWithOutExtension(listItem.Name, MasterExtensions, out fileNameWithoutExtension);
		stringBuilder.Append(fileNameWithoutExtension);
		return stringBuilder.ToString();
	}

	internal void SetTextField(string newValue, Guid fieldId)
	{
		if (newValue == null)
		{
			newValue = string.Empty;
		}
		ListItem[fieldId] = newValue;
	}
}
