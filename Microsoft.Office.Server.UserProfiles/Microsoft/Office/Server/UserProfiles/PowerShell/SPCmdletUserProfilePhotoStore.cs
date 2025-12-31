using System;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Management.Automation;
using System.Net;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Update", "SPProfilePhotoStore")]
internal sealed class SPCmdletUserProfilePhotoStore : SPCmdlet
{
	private SPSitePipeBind m_SiteMySiteHost;

	private UserProfileManager m_userProfileManager;

	private Microsoft.Office.Server.UserProfiles.SafeSPFolderHandle m_profilePicFolderHandle;

	private bool? m_createThumbnailsForImportedPhotos = null;

	private bool? m_noDelete = null;

	private Uri m_oldBaseUri;

	private Uri m_newBaseUri;

	[Parameter(Mandatory = true, ValueFromPipeline = true)]
	[ValidateNotNull]
	public SPSitePipeBind MySiteHostLocation
	{
		get
		{
			return m_SiteMySiteHost;
		}
		set
		{
			m_SiteMySiteHost = value;
		}
	}

	[Parameter(Mandatory = false)]
	public bool CreateThumbnailsForImportedPhotos
	{
		get
		{
			return m_createThumbnailsForImportedPhotos.Value;
		}
		set
		{
			m_createThumbnailsForImportedPhotos = value;
		}
	}

	[Parameter(Mandatory = false)]
	public bool NoDelete
	{
		get
		{
			return m_noDelete.Value;
		}
		set
		{
			m_noDelete = value;
		}
	}

	[Parameter(Mandatory = false)]
	public Uri OldBaseUri
	{
		get
		{
			return m_oldBaseUri;
		}
		set
		{
			m_oldBaseUri = value;
		}
	}

	[Parameter(Mandatory = false)]
	public Uri NewBaseUri
	{
		get
		{
			return m_newBaseUri;
		}
		set
		{
			m_newBaseUri = value;
		}
	}

	protected override void InternalValidate()
	{
		SPSite sPSite = MySiteHostLocation.Read();
		if (sPSite == null)
		{
			string message = StringResourceManager.GetString("Powershell_MovePictures_NullMySiteHost_Text");
			ThrowTerminatingError(new ArgumentException(message), ErrorCategory.InvalidArgument, null);
		}
		SPServiceContext sPServiceContext = SPServiceContext.GetContext(sPSite);
		if (sPServiceContext == null)
		{
			string message2 = StringResourceManager.GetString("Powershell_MovePictures_ServerContextNotFound_Text");
			ThrowTerminatingError(new ArgumentException(message2), ErrorCategory.ObjectNotFound, null);
		}
		m_userProfileManager = new UserProfileManager(sPServiceContext);
		if (m_userProfileManager == null)
		{
			string message3 = StringResourceManager.GetString("Powershell_MovePictures_ProfManagerNotFound_Text");
			ThrowTerminatingError(new ArgumentException(message3), ErrorCategory.ObjectNotFound, null);
		}
		if (!m_userProfileManager.IsProfileAdmin)
		{
			string message4 = StringResourceManager.GetString("Powershell_MovePictures_NotProfileAdmin_Text");
			ThrowTerminatingError(new ArgumentException(message4), ErrorCategory.InvalidOperation, null);
		}
		try
		{
			m_profilePicFolderHandle = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetOrCreatePictureFolder(m_userProfileManager.MySiteHostUrl, ProfileType.User, createIfNotFound: true);
		}
		catch (DirectoryNotFoundException exception)
		{
			ThrowTerminatingError(exception, ErrorCategory.ObjectNotFound, null);
		}
	}

	private bool TryGetPicture(string pictureUrl, SPWeb web, string strGenericError, bool fWriteException, out byte[] binaryPicture)
	{
		binaryPicture = null;
		Uri uri = new Uri(pictureUrl);
		SPFile file = web.GetFile(uri.AbsolutePath);
		if (file.Exists)
		{
			try
			{
				binaryPicture = file.OpenBinary();
			}
			catch (Exception ex)
			{
				if (fWriteException)
				{
					WriteError(new SPException(strGenericError + ex.ToString()), ErrorCategory.WriteError, null);
					binaryPicture = null;
				}
				return false;
			}
			return true;
		}
		if (fWriteException)
		{
			string format = StringResourceManager.GetString("Powershell_MovePictures_FileNotFound_Text");
			format = string.Format(CultureInfo.CurrentCulture, format, new object[1] { pictureUrl });
			WriteError(new FileNotFoundException(strGenericError + format), ErrorCategory.WriteError, null);
			binaryPicture = null;
		}
		return false;
	}

	protected override void InternalProcessRecord()
	{
		if (!m_createThumbnailsForImportedPhotos.HasValue)
		{
			foreach (UserProfile item in m_userProfileManager)
			{
				try
				{
					object value = item["PictureURL"].Value;
					if (value != null && !string.IsNullOrEmpty((string)value))
					{
						string text = item["PictureURL"].Value.ToString();
						string text2 = text;
						string text3 = null;
						Uri uri = new Uri(text);
						if (OldBaseUri != null && NewBaseUri != null && SPUtility.UrlSubsumes(uri, OldBaseUri, caseSensitive: false) != -1)
						{
							Uri uri2 = SPUtility.RebaseUri(OldBaseUri, NewBaseUri, uri);
							if (uri2 != null)
							{
								text3 = uri2.OriginalString;
								text = text3;
							}
						}
						string format = StringResourceManager.GetString("Powershell_MovePictures_GenericError_Text");
						format = string.Format(CultureInfo.InvariantCulture, format, new object[2]
						{
							text,
							(string)item["AccountName"].Value
						});
						string fileNameWithoutExtension = Path.GetFileNameWithoutExtension(text);
						bool flag = false;
						if (fileNameWithoutExtension.EndsWith("_MThumb", StringComparison.Ordinal))
						{
							int num = text.LastIndexOf("_MThumb");
							text2 = text.Substring(0, num) + text.Substring(num).Replace("_MThumb", "_LThumb");
							flag = true;
						}
						bool flag2 = false;
						byte[] binaryPicture = null;
						try
						{
							using SPSite sPSite = new SPSite(text2);
							using SPWeb web = sPSite.RootWeb;
							if (!TryGetPicture(text2, web, format, !flag, out binaryPicture))
							{
								text2 = text;
								TryGetPicture(text2, web, format, fWriteException: true, out binaryPicture);
							}
						}
						catch (FileNotFoundException)
						{
							try
							{
								WebClient webClient = new WebClient();
								CredentialCache credentialCache = new CredentialCache();
								credentialCache.Add(new Uri(text), "Ntlm", CredentialCache.DefaultNetworkCredentials);
								webClient.Credentials = credentialCache;
								binaryPicture = webClient.DownloadData(new Uri(text2));
							}
							catch (Exception ex2)
							{
								WriteError(new SPException(format + ex2.ToString()), ErrorCategory.WriteError, null);
								binaryPicture = null;
							}
						}
						if (binaryPicture != null)
						{
							string text4 = item.GenerateFileName(bCollision: false);
							string text5 = ".jpg";
							try
							{
								using MemoryStream stream = new MemoryStream(binaryPicture);
								using Bitmap original = new Bitmap(stream, useIcm: true);
								Microsoft.Office.Server.UserProfiles.UserProfilePhotos.CreateThumbnail(original, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.LargeThumbnailSize, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.LargeThumbnailSize, m_profilePicFolderHandle.Folder, text4 + "_LThumb" + text5);
								SPFile sPFile = Microsoft.Office.Server.UserProfiles.UserProfilePhotos.CreateThumbnail(original, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.MediumThumbnailSize, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.MediumThumbnailSize, m_profilePicFolderHandle.Folder, text4 + "_MThumb" + text5);
								Microsoft.Office.Server.UserProfiles.UserProfilePhotos.CreateThumbnail(original, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.SmallThumbnailSize, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.SmallThumbnailSize, m_profilePicFolderHandle.Folder, text4 + "_SThumb" + text5);
								text3 = UrlUtility.EnsureTrailingSlash(m_userProfileManager.MySiteHostUrl) + sPFile.Url;
							}
							catch (Exception ex3)
							{
								WriteError(new SPException(format + ex3.ToString()), ErrorCategory.WriteError, null);
								flag2 = true;
							}
						}
						if (text3 != null && !flag2)
						{
							if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.UseEnhancedBrowserCachingForUserPhotos)
							{
								item.UpdatePictureUrlAndTimestamp(text3, item.HasPlaceholderPicture, allowUnsafeUpdates: false);
							}
							else
							{
								item["PictureURL"].Value = text3;
								item.Commit();
							}
							string format2 = StringResourceManager.GetString("Powershell_MovePictures_PhotoMoved_Text");
							format2 = string.Format(CultureInfo.InvariantCulture, format2, new object[2]
							{
								item["AccountName"].ToString(),
								DateTime.Now.ToLongTimeString()
							});
							WriteVerbose(format2);
						}
					}
				}
				catch (Exception ex4)
				{
					string format3 = StringResourceManager.GetString("Powershell_MovePictures_GenericError_Text");
					format3 = string.Format(CultureInfo.InvariantCulture, format3, new object[2]
					{
						string.Empty,
						(string)item["AccountName"].Value
					});
					WriteError(new SPException(format3 + ex4.ToString()), ErrorCategory.WriteError, null);
				}
			}
			return;
		}
		string mySiteHostUrl = m_userProfileManager.MySiteHostUrl;
		using SPSite sPSite2 = new SPSite(mySiteHostUrl);
		using SPWeb sPWeb = sPSite2.RootWeb;
		string text6 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetImportPhotoListUrl(ProfileType.User) + "/" + Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetImportPhotoFolderName(sPWeb.Locale) + "/";
		foreach (UserProfile item2 in m_userProfileManager)
		{
			string importPhotoFilename = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetImportPhotoFilename(m_userProfileManager, item2.RecordId);
			string strUrl = text6 + importPhotoFilename;
			SPFile file = sPWeb.GetFile(strUrl);
			if (file == null || !file.Exists)
			{
				continue;
			}
			string format4 = StringResourceManager.GetString("Powershell_MovePictures_GenericError_Text");
			format4 = string.Format(CultureInfo.InvariantCulture, format4, new object[2]
			{
				file.ToString(),
				(string)item2["AccountName"].Value
			});
			byte[] array = null;
			try
			{
				array = file.OpenBinary();
			}
			catch (Exception ex5)
			{
				WriteError(new SPException(format4 + ex5.ToString()), ErrorCategory.WriteError, null);
				array = null;
			}
			if (array == null)
			{
				continue;
			}
			string text7 = item2.GenerateFileName(bCollision: false);
			string text8 = ".jpg";
			string text9 = null;
			bool flag3 = true;
			try
			{
				using MemoryStream stream2 = new MemoryStream(array);
				using Bitmap original2 = new Bitmap(stream2, useIcm: true);
				Microsoft.Office.Server.UserProfiles.UserProfilePhotos.CreateThumbnail(original2, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.LargeThumbnailSize, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.LargeThumbnailSize, m_profilePicFolderHandle.Folder, text7 + "_LThumb" + text8);
				SPFile sPFile2 = Microsoft.Office.Server.UserProfiles.UserProfilePhotos.CreateThumbnail(original2, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.MediumThumbnailSize, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.MediumThumbnailSize, m_profilePicFolderHandle.Folder, text7 + "_MThumb" + text8);
				Microsoft.Office.Server.UserProfiles.UserProfilePhotos.CreateThumbnail(original2, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.SmallThumbnailSize, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.SmallThumbnailSize, m_profilePicFolderHandle.Folder, text7 + "_SThumb" + text8);
				text9 = m_userProfileManager.MySiteHostUrl + sPFile2.Url;
			}
			catch (Exception ex6)
			{
				WriteError(new SPException(format4 + ex6.ToString()), ErrorCategory.WriteError, null);
				flag3 = false;
			}
			if (flag3 && text9 != null)
			{
				if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.UseEnhancedBrowserCachingForUserPhotos)
				{
					item2.UpdatePictureUrlAndTimestamp(text9, isPlaceholderPicture: false, allowUnsafeUpdates: false);
				}
				else
				{
					item2["PictureURL"].Value = text9;
					item2.Commit();
				}
				if (!m_noDelete.HasValue || m_noDelete == false)
				{
					file.Delete();
				}
			}
		}
	}

	protected override void InternalDispose()
	{
		if (m_profilePicFolderHandle != null)
		{
			m_profilePicFolderHandle.Dispose();
			m_profilePicFolderHandle = null;
		}
	}
}
