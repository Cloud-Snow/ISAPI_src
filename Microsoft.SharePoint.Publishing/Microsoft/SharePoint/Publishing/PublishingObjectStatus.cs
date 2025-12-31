using System;
using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Administration;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Encapsulates the object status (version, deployment, times created or modified, etc.) for a generic SharePoint Publishing object.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PublishingObjectStatus
{
	private PublishingObjectType objectType;

	private string url;

	private string publishingUrl;

	private string pathName;

	private decimal lastMajorVersion;

	private DateTime lastMajorModifiedTime;

	private decimal lastMinorVersion;

	private DateTime lastMinorModifiedTime;

	private DateTime scheduledStartTime;

	private DateTime scheduledEndTime;

	private SPModerationStatusType moderationStatus;

	private string description;

	/// <summary>Gets or sets the object type.</summary>
	public PublishingObjectType ObjectType
	{
		get
		{
			return objectType;
		}
		set
		{
			objectType = value;
		}
	}

	/// <summary>Gets or sets the URL.</summary>
	public string Url
	{
		get
		{
			return url;
		}
		set
		{
			url = value;
		}
	}

	/// <summary>Gets or sets the URL of the publishing object.</summary>
	public string PublishingUrl
	{
		get
		{
			return publishingUrl;
		}
		set
		{
			publishingUrl = value;
		}
	}

	/// <summary>Gets or sets the path name.</summary>
	public string PathName
	{
		get
		{
			return pathName;
		}
		set
		{
			pathName = value;
		}
	}

	/// <summary>Gets or sets the description of the publishing object.</summary>
	public string Description
	{
		get
		{
			return description;
		}
		set
		{
			description = value;
		}
	}

	/// <summary>Gets or sets the last major version.</summary>
	public decimal LastMajorVersion
	{
		get
		{
			return lastMajorVersion;
		}
		set
		{
			lastMajorVersion = value;
		}
	}

	/// <summary>Gets or sets the last major modified time.</summary>
	public DateTime LastMajorModifiedTime
	{
		get
		{
			return lastMajorModifiedTime;
		}
		set
		{
			lastMajorModifiedTime = value;
		}
	}

	/// <summary>Gets or sets the last minor version.</summary>
	public decimal LastMinorVersion
	{
		get
		{
			return lastMinorVersion;
		}
		set
		{
			lastMinorVersion = value;
		}
	}

	/// <summary>Gets or sets the last minor modified time.</summary>
	public DateTime LastMinorModifiedTime
	{
		get
		{
			return lastMinorModifiedTime;
		}
		set
		{
			lastMinorModifiedTime = value;
		}
	}

	/// <summary>Gets or sets the scheduled start time.</summary>
	public DateTime ScheduledStartTime
	{
		get
		{
			return scheduledStartTime;
		}
		set
		{
			scheduledStartTime = value;
		}
	}

	/// <summary>Gets or sets the scheduled end time.</summary>
	public DateTime ScheduledEndTime
	{
		get
		{
			return scheduledEndTime;
		}
		set
		{
			scheduledEndTime = value;
		}
	}

	/// <summary>Gets or sets the moderation status.</summary>
	public SPModerationStatusType ModerationStatus
	{
		get
		{
			return moderationStatus;
		}
		set
		{
			moderationStatus = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public PublishingObjectStatus()
	{
	}

	internal static PublishingObjectStatus GetObjectStatus(SPFile file, string fullUrl)
	{
		CommonUtilities.ConfirmNotNull(file, "file");
		if (!file.Exists)
		{
			return FileNotFoundStatus(fullUrl, file);
		}
		PublishingObjectStatus publishingObjectStatus = new PublishingObjectStatus();
		publishingObjectStatus.objectType = PublishingObjectType.File;
		string empty = string.Empty;
		try
		{
			empty = file.UIVersionLabel;
		}
		catch (FileNotFoundException)
		{
			return FileNotFoundStatus(fullUrl, file);
		}
		catch (ArgumentException)
		{
			return UncontrolledFileStatus(fullUrl);
		}
		SPListItem sPListItem = null;
		try
		{
			sPListItem = file.Item;
		}
		catch (SPException)
		{
			return UncontrolledFileStatus(fullUrl);
		}
		string text = fullUrl;
		string urlForPublishing = GetUrlForPublishing(sPListItem, isReusableContent: false);
		if (!string.IsNullOrEmpty(urlForPublishing))
		{
			text = urlForPublishing;
		}
		publishingObjectStatus.Url = fullUrl;
		publishingObjectStatus.PublishingUrl = text;
		if (sPListItem != null && PublishingPage.IsPublishingPage(sPListItem))
		{
			PublishingPage publishingPage = PublishingPage.GetPublishingPage(sPListItem);
			publishingObjectStatus.scheduledStartTime = publishingPage.StartDate;
			publishingObjectStatus.scheduledEndTime = publishingPage.EndDate;
		}
		else
		{
			publishingObjectStatus.scheduledStartTime = DateTime.MinValue;
			publishingObjectStatus.scheduledEndTime = DateTime.MaxValue;
		}
		if (sPListItem != null && sPListItem.ModerationInformation != null)
		{
			publishingObjectStatus.ModerationStatus = sPListItem.ModerationInformation.Status;
		}
		bool flag = true;
		if (sPListItem != null && sPListItem.ListItems != null)
		{
			SPList list = sPListItem.ListItems.List;
			if (list != null)
			{
				flag = list.EnableMinorVersions;
			}
		}
		if (flag)
		{
			if (CommonUtilities.IsMajorVersion(empty))
			{
				publishingObjectStatus.lastMajorVersion = CommonUtilities.GetFullVersionFromUIVersion(empty);
				publishingObjectStatus.lastMinorVersion = 0m;
				publishingObjectStatus.lastMajorModifiedTime = file.TimeLastModified;
				publishingObjectStatus.lastMinorModifiedTime = DateTime.MinValue;
			}
			else
			{
				publishingObjectStatus.lastMajorVersion = 0m;
				publishingObjectStatus.lastMinorVersion = CommonUtilities.GetFullVersionFromUIVersion(empty);
				publishingObjectStatus.lastMajorModifiedTime = DateTime.MinValue;
				publishingObjectStatus.lastMinorModifiedTime = file.TimeLastModified;
			}
		}
		else if (file.Level == SPFileLevel.Published)
		{
			publishingObjectStatus.lastMajorVersion = CommonUtilities.GetFullVersionFromUIVersion(empty);
			publishingObjectStatus.lastMinorVersion = 0m;
			publishingObjectStatus.lastMajorModifiedTime = file.TimeLastModified;
			publishingObjectStatus.lastMinorModifiedTime = DateTime.MinValue;
		}
		else
		{
			publishingObjectStatus.lastMajorVersion = 0m;
			publishingObjectStatus.lastMinorVersion = new decimal(0.1);
			publishingObjectStatus.lastMajorModifiedTime = DateTime.MinValue;
			publishingObjectStatus.lastMinorModifiedTime = file.TimeLastModified;
		}
		int num = 0;
		SPFileVersion sPFileVersion = null;
		int num2 = 0;
		SPFileVersion sPFileVersion2 = null;
		foreach (SPFileVersion version in file.Versions)
		{
			if (CommonUtilities.IsMajorVersion(version.VersionLabel))
			{
				if (version.ID > num)
				{
					num = version.ID;
					sPFileVersion = version;
				}
			}
			else if (version.ID > num2)
			{
				num2 = version.ID;
				sPFileVersion2 = version;
			}
		}
		if (sPFileVersion != null)
		{
			decimal majorVersionFromUIVersion = CommonUtilities.GetMajorVersionFromUIVersion(sPFileVersion.VersionLabel);
			if (majorVersionFromUIVersion > publishingObjectStatus.lastMajorVersion)
			{
				publishingObjectStatus.lastMajorVersion = majorVersionFromUIVersion;
				publishingObjectStatus.lastMajorModifiedTime = sPFileVersion.Created;
			}
		}
		if (flag && sPFileVersion2 != null)
		{
			decimal fullVersionFromUIVersion = CommonUtilities.GetFullVersionFromUIVersion(sPFileVersion2.VersionLabel);
			if (fullVersionFromUIVersion > publishingObjectStatus.LastMinorVersion)
			{
				publishingObjectStatus.lastMinorVersion = fullVersionFromUIVersion;
				publishingObjectStatus.lastMinorModifiedTime = sPFileVersion2.Created;
			}
		}
		return publishingObjectStatus;
	}

	internal static PublishingObjectStatus GetObjectStatus(SPListItem listItem, string fullUrl)
	{
		CommonUtilities.ConfirmNotNull(listItem, "listItem");
		CommonUtilities.ConfirmNotNull(listItem[FieldId.LastModifiedDate], "listItem[FieldId.LastModifiedDate]");
		if (listItem.File != null)
		{
			return GetObjectStatus(listItem.File, fullUrl);
		}
		bool isReusableContent = listItem.ContentType != null && listItem.ContentType.Parent != null && (listItem.ContentType.Parent.Id == ContentTypeId.ReusableText || listItem.ContentType.Parent.Id == ContentTypeId.ReusableHtml);
		string text = fullUrl;
		string urlForPublishing = GetUrlForPublishing(listItem, isReusableContent);
		if (!string.IsNullOrEmpty(urlForPublishing))
		{
			text = urlForPublishing;
		}
		PublishingObjectStatus publishingObjectStatus = new PublishingObjectStatus();
		publishingObjectStatus.Url = text;
		publishingObjectStatus.objectType = PublishingObjectType.ListItem;
		publishingObjectStatus.lastMajorVersion = 0m;
		publishingObjectStatus.lastMajorModifiedTime = DateTime.Parse(listItem[FieldId.LastModifiedDate].ToString(), CultureInfo.CurrentCulture);
		publishingObjectStatus.lastMinorVersion = 0m;
		publishingObjectStatus.lastMinorModifiedTime = DateTime.MinValue;
		int num = 0;
		SPListItemVersion sPListItemVersion = null;
		int num2 = 0;
		SPListItemVersion sPListItemVersion2 = null;
		foreach (SPListItemVersion version in listItem.Versions)
		{
			if (version.VersionId > num)
			{
				num = version.VersionId;
				sPListItemVersion = version;
			}
			if (version.VersionId > num2 && version.Level == SPFileLevel.Published)
			{
				num2 = version.VersionId;
				sPListItemVersion2 = version;
			}
		}
		if (sPListItemVersion != null)
		{
			decimal num3 = ((sPListItemVersion2 != null) ? CommonUtilities.GetMajorVersionFromUIVersion(sPListItemVersion2.VersionLabel) : 0m);
			decimal majorVersionFromUIVersion = CommonUtilities.GetMajorVersionFromUIVersion(sPListItemVersion.VersionLabel);
			if (num3 > publishingObjectStatus.lastMajorVersion)
			{
				publishingObjectStatus.lastMajorVersion = num3;
				publishingObjectStatus.LastMajorModifiedTime = sPListItemVersion2.Created;
			}
			if (majorVersionFromUIVersion > num3)
			{
				publishingObjectStatus.lastMinorVersion = decimal.Parse(num3.ToString(CultureInfo.InvariantCulture) + "." + (majorVersionFromUIVersion - num3).ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);
				publishingObjectStatus.lastMinorModifiedTime = sPListItemVersion.Created;
			}
		}
		if (PublishingPage.IsPublishingPage(listItem))
		{
			PublishingPage publishingPage = PublishingPage.GetPublishingPage(listItem);
			publishingObjectStatus.scheduledStartTime = publishingPage.StartDate;
			publishingObjectStatus.scheduledEndTime = publishingPage.EndDate;
		}
		else
		{
			publishingObjectStatus.scheduledStartTime = DateTime.MinValue;
			publishingObjectStatus.scheduledEndTime = DateTime.MaxValue;
		}
		if (listItem != null && listItem.ModerationInformation != null)
		{
			publishingObjectStatus.ModerationStatus = listItem.ModerationInformation.Status;
		}
		return publishingObjectStatus;
	}

	internal static PublishingObjectStatus GetObjectStatus(string url)
	{
		return GetObjectStatus(url, null, excludeMatches: true);
	}

	internal static PublishingObjectStatus GetObjectStatus(string url, SPFile thisPageFile, bool excludeMatches)
	{
		SPSecurity.CatchAccessDeniedException = false;
		if (ConsoleUtilities.IsJavascriptUrl(url) || ConsoleUtilities.IsMailtoUrl(url) || ConsoleUtilities.IsNewsUrl(url))
		{
			return UncontrolledFileStatus(url);
		}
		SPSite sPSite = null;
		SPWeb sPWeb = null;
		try
		{
			try
			{
				sPSite = new SPSite(url);
			}
			catch (FileNotFoundException)
			{
				return FileNotFoundStatus(url, null);
			}
			catch (UriFormatException)
			{
				try
				{
					if (SPContext.Current.Site.RootWeb.GetObject(url) is SPListItem listItem)
					{
						return GetObjectStatus(listItem, url);
					}
					return UncontrolledFileStatus(url);
				}
				catch (UriFormatException)
				{
					return UncontrolledFileStatus(url);
				}
				catch (FileNotFoundException)
				{
					string requestUrl = SPContext.Current.Site.MakeFullUrl(url);
					try
					{
						sPSite = new SPSite(requestUrl);
					}
					catch (FileNotFoundException)
					{
						return UncontrolledFileStatus(url);
					}
					catch (UriFormatException)
					{
						throw;
					}
				}
				catch (SPException)
				{
					ULS.SendTraceTag(913799533u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Trying to create SPSite from URL, but got COMException: {0}", url);
					return UncontrolledFileStatus(url);
				}
			}
			try
			{
				sPWeb = sPSite.OpenWeb();
			}
			catch (FileNotFoundException)
			{
				return UncontrolledFileStatus(url);
			}
			string hostName = SPContext.GetContext(HttpContext.Current).Site.HostName;
			SPFile file;
			try
			{
				file = sPWeb.GetFile(url);
			}
			catch (FileNotFoundException)
			{
				return UncontrolledFileStatus(url);
			}
			catch (ArgumentException)
			{
				try
				{
					string welcomePage = sPWeb.RootFolder.WelcomePage;
					if (!(sPSite.HostName == hostName))
					{
						return UncontrolledFileStatus(url);
					}
					file = sPWeb.GetFile(welcomePage);
				}
				catch (ArgumentException)
				{
					return UncontrolledFileStatus(url);
				}
			}
			catch (IndexOutOfRangeException)
			{
				try
				{
					string welcomePage2 = sPWeb.RootFolder.WelcomePage;
					if (!(sPSite.HostName == hostName))
					{
						return UncontrolledFileStatus(url);
					}
					file = sPWeb.GetFile(welcomePage2);
				}
				catch (IndexOutOfRangeException)
				{
					return UncontrolledFileStatus(url);
				}
				catch (ArgumentException)
				{
					return UncontrolledFileStatus(url);
				}
			}
			if (!file.Exists)
			{
				SPFolder folder = sPWeb.GetFolder(url);
				if (!folder.Exists)
				{
					return FileNotFoundStatus(url, file);
				}
				return UncontrolledFileStatus(url);
			}
			if (file != null)
			{
				string text = file.ServerRelativeUrl;
				try
				{
					Uri uri = new Uri(url);
					text = uri.AbsolutePath;
				}
				catch (UriFormatException)
				{
				}
				catch (ArgumentNullException)
				{
				}
				if (excludeMatches && thisPageFile != null && string.CompareOrdinal(text.ToUpperInvariant(), new Uri(thisPageFile.ParentFolder.ParentWeb.Site.MakeFullUrl(thisPageFile.ServerRelativeUrl)).AbsolutePath.ToUpperInvariant()) == 0)
				{
					return UncontrolledFileStatus(url);
				}
				return GetObjectStatus(file, url);
			}
			return null;
		}
		catch (UnauthorizedAccessException)
		{
			return UnauthorizedFileStatus(url);
		}
		finally
		{
			sPWeb?.Dispose();
			sPSite?.Dispose();
		}
	}

	internal static Collection<PublishingObjectStatus> GetDeploymentObjectStatusCollection(string sourceObjectUrl)
	{
		CommonUtilities.ConfirmNotNull(sourceObjectUrl, "sourceObjectUrl");
		Collection<PublishingObjectStatus> collection = new Collection<PublishingObjectStatus>();
		ContentDeploymentPathCollection allPaths = ContentDeploymentPath.GetAllPaths();
		foreach (ContentDeploymentPath item in allPaths)
		{
			string sourceSiteUrl = item.SourceSiteUrl;
			if (sourceObjectUrl.StartsWith(sourceSiteUrl, StringComparison.OrdinalIgnoreCase))
			{
				string objectUrl = CommonUtilities.ConcatUrls(item.DestinationSiteUrl, sourceObjectUrl.Remove(0, sourceSiteUrl.Length));
				using PublishingServiceClient publishingServiceClient = new PublishingServiceClient(item.DestinationSiteUrl);
				publishingServiceClient.Credentials = item.GetCredentialCache(item.DestinationSiteUrl);
				publishingServiceClient.PreAuthenticate = true;
				PublishingObjectStatus objectStatus = publishingServiceClient.GetObjectStatus(objectUrl);
				objectStatus.pathName = item.Name;
				collection.Add(objectStatus);
			}
		}
		return collection;
	}

	internal static PublishingObjectStatus UncontrolledFileStatus(string url)
	{
		PublishingObjectStatus publishingObjectStatus = new PublishingObjectStatus();
		publishingObjectStatus.ObjectType = PublishingObjectType.Undefined;
		publishingObjectStatus.url = url;
		publishingObjectStatus.lastMajorVersion = 1m;
		publishingObjectStatus.lastMinorVersion = 0m;
		publishingObjectStatus.lastMajorModifiedTime = DateTime.MinValue;
		publishingObjectStatus.lastMinorModifiedTime = DateTime.MinValue;
		return publishingObjectStatus;
	}

	internal static PublishingObjectStatus MisunderstoodFileStatus(string url)
	{
		PublishingObjectStatus publishingObjectStatus = new PublishingObjectStatus();
		publishingObjectStatus.ObjectType = PublishingObjectType.Undefined;
		publishingObjectStatus.url = url;
		publishingObjectStatus.lastMajorVersion = 0m;
		publishingObjectStatus.LastMinorVersion = new decimal(0.1);
		return publishingObjectStatus;
	}

	internal static PublishingObjectStatus CatastrophicFailure(string url, string message)
	{
		PublishingObjectStatus publishingObjectStatus = new PublishingObjectStatus();
		publishingObjectStatus.ObjectType = PublishingObjectType.UnrecoverableFailure;
		publishingObjectStatus.Url = url;
		publishingObjectStatus.Description = message;
		return publishingObjectStatus;
	}

	internal static PublishingObjectStatus UnauthorizedFileStatus(string url)
	{
		PublishingObjectStatus publishingObjectStatus = new PublishingObjectStatus();
		publishingObjectStatus.ObjectType = PublishingObjectType.AccessDenied;
		publishingObjectStatus.url = url;
		publishingObjectStatus.lastMajorVersion = 0m;
		publishingObjectStatus.LastMinorVersion = new decimal(0.1);
		return publishingObjectStatus;
	}

	internal static PublishingObjectStatus FileNotFoundStatus(string url, SPFile file)
	{
		PublishingObjectStatus publishingObjectStatus = null;
		if (file != null)
		{
			if (CommonUtilities.IsLayoutsUrl(file.Url) || ConsoleUtilities.IsWebResourceUrl(file.Url))
			{
				publishingObjectStatus = UncontrolledFileStatus(url);
			}
		}
		else if (url != null)
		{
			try
			{
				Uri uri = new Uri(url);
				if (CommonUtilities.IsLayoutsUrl(uri.PathAndQuery) || ConsoleUtilities.IsWebResourceUrl(uri.PathAndQuery))
				{
					publishingObjectStatus = UncontrolledFileStatus(url);
				}
			}
			catch (UriFormatException)
			{
			}
		}
		if (publishingObjectStatus == null)
		{
			publishingObjectStatus = new PublishingObjectStatus();
			publishingObjectStatus.ObjectType = PublishingObjectType.FileNotFound;
			publishingObjectStatus.url = url;
			publishingObjectStatus.lastMajorVersion = 0m;
			publishingObjectStatus.LastMinorVersion = new decimal(0.1);
		}
		return publishingObjectStatus;
	}

	internal static string GetUrlForPublishing(SPListItem listItem, bool isReusableContent)
	{
		string empty = string.Empty;
		if (listItem == null || PublishingPage.IsPublishingPage(listItem))
		{
			return empty;
		}
		return GetUrlForListItemEditPage(listItem, isReusableContent, editMode: false);
	}

	internal static string GetUrlForListItemEditPage(SPListItem listItem, bool isReusableContent, bool editMode)
	{
		string empty = string.Empty;
		empty = "/" + listItem.ParentList.ParentWeb.ServerRelativeUrl.TrimEnd('/').TrimStart('/');
		empty = empty.TrimEnd('/') + "/";
		empty += listItem.ParentList.RootFolder.Url.TrimEnd('/').TrimStart('/');
		if (!isReusableContent)
		{
			empty = empty.TrimEnd('/') + "/Forms";
		}
		if (editMode)
		{
			return empty.TrimEnd('/') + "/EditForm.aspx?ID=" + SPHttpUtility.UrlKeyValueEncode(listItem.ID);
		}
		return empty.TrimEnd('/') + "/DispForm.aspx?ID=" + SPHttpUtility.UrlKeyValueEncode(listItem.ID);
	}
}
