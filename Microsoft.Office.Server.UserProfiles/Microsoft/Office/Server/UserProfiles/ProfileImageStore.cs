using System;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.UserProfiles;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(Name = "ProfileImageStore", ServerTypeId = "BF44B08E-8B09-4A8F-AF01-9492B8785D94")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class ProfileImageStore
{
	private UserProfile m_UserProfile;

	private SPServiceContext m_ServiceContext;

	private string m_MySiteHostUrl;

	private static string[] imageExtensions = new string[5] { ".jpg", ".jpeg", ".jpe", ".png", ".bmp" };

	private UserProfile UserProfile
	{
		get
		{
			if (m_UserProfile == null)
			{
				m_UserProfile = ProfileLoader.GetProfileLoader(m_ServiceContext).GetUserProfile();
			}
			return m_UserProfile;
		}
	}

	private string MySiteHostUrl
	{
		get
		{
			if (m_MySiteHostUrl == null)
			{
				m_MySiteHostUrl = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetMySitePortalUrl(UserProfile, string.Empty, layouts: false);
			}
			return m_MySiteHostUrl;
		}
	}

	[ClientCallable]
	public ProfileImageStore()
		: this(null)
	{
	}

	public ProfileImageStore(UserProfile profile)
		: this(profile, SPServiceContext.Current)
	{
	}

	public ProfileImageStore(UserProfile profile, SPServiceContext context)
	{
		m_UserProfile = profile;
		m_ServiceContext = context;
	}

	[ClientCallable]
	public string[] SaveUploadedFile(int profileType, string fileNamePrefix, bool isFeedAttachment, string clientFilePath, int fileSize, Stream fileStream)
	{
		if (fileNamePrefix == null)
		{
			throw new ArgumentNullException("fileNamePrefix");
		}
		if (clientFilePath == null)
		{
			throw new ArgumentNullException("clientFilePath");
		}
		if (fileStream == null)
		{
			throw new ArgumentNullException("fileStream");
		}
		bool flag = IsImagePath(clientFilePath);
		using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = new Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext("ProfileImageStore.SaveUploadedFile", new Uri(MySiteHostUrl));
		if (sPS2SMonitoredAppExecutionContext.IsLocal)
		{
			try
			{
				string baseClientFileName = Path.GetFileNameWithoutExtension(clientFilePath);
				string[] urls = null;
				if (isFeedAttachment)
				{
					if (flag)
					{
						string previewUrl;
						string text = Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.PutImage(UserProfile, fileStream, fileNamePrefix, out previewUrl);
						urls = new string[4]
						{
							text,
							Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.GetAbsolutePreviewUrl(MySiteHostUrl, previewUrl),
							baseClientFileName,
							previewUrl
						};
					}
					else
					{
						string fileName = Path.GetFileName(clientFilePath);
						string iconUrl;
						string text2 = Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.PutFile(UserProfile, fileName, fileStream, fileNamePrefix, out iconUrl);
						urls = new string[4]
						{
							text2,
							Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.GetAbsolutePreviewUrl(MySiteHostUrl, iconUrl),
							fileName,
							iconUrl
						};
					}
				}
				else
				{
					using BinaryReader binaryReader = new BinaryReader(fileStream);
					using (fileStream = new MemoryStream(binaryReader.ReadBytes(fileSize)))
					{
						Bitmap bitmap = new Bitmap(fileStream, useIcm: true);
						try
						{
							SPSecurity.RunWithElevatedPrivileges(delegate
							{
								Microsoft.Office.Server.UserProfiles.SafeSPFolderHandle folderHandle = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetOrCreatePictureFolder(MySiteHostUrl, (ProfileType)profileType, createIfNotFound: true);
								try
								{
									Microsoft.Office.Server.UserProfiles.Helpers.RunWithAllowUnsafeUpdates(folderHandle.Folder.ParentWeb, delegate
									{
										string name = ((profileType == 1) ? UserProfile.GenerateFileName(bCollision: false) : baseClientFileName);
										Microsoft.Office.Server.UserProfiles.UserProfilePhotos.CreateThumbnail(bitmap, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.SmallThumbnailSize, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.SmallThumbnailSize, folderHandle.Folder, BuildFileName(fileNamePrefix, name, "_SThumb"));
										Microsoft.Office.Server.UserProfiles.UserProfilePhotos.CreateThumbnail(bitmap, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.LargeThumbnailSize, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.LargeThumbnailSize, folderHandle.Folder, BuildFileName(fileNamePrefix, name, "_LThumb"));
										SPFile sPFile = Microsoft.Office.Server.UserProfiles.UserProfilePhotos.CreateThumbnail(bitmap, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.MediumThumbnailSize, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.MediumThumbnailSize, folderHandle.Folder, BuildFileName(fileNamePrefix, name, "_MThumb"));
										urls = new string[1] { UrlUtility.EnsureTrailingSlash(MySiteHostUrl) + sPFile.Url };
									});
								}
								finally
								{
									if (folderHandle != null)
									{
										((IDisposable)folderHandle).Dispose();
									}
								}
							});
						}
						finally
						{
							if (bitmap != null)
							{
								((IDisposable)bitmap).Dispose();
							}
						}
					}
				}
				return urls;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2420928u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "ProfileImageStore.SaveUploadedFile: Exception: {0}", ex.ToString());
				throw;
			}
		}
		ProfileImageStore profileImageStore = new ProfileImageStore(sPS2SMonitoredAppExecutionContext.ClientContext);
		ClientArrayResult<string> clientArrayResult = profileImageStore.SaveUploadedFile(profileType, fileNamePrefix, isFeedAttachment, clientFilePath, fileSize, fileStream);
		sPS2SMonitoredAppExecutionContext.ClientContext.ExecuteQuery();
		string[] value = clientArrayResult.Value;
		if (isFeedAttachment && value != null && value.Length > 3)
		{
			value[1] = Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.GetAbsolutePreviewUrl(MySiteHostUrl, value[3]);
		}
		return value;
	}

	private static string BuildFileName(string prefix, string name, string suffix)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0}{1}{2}.jpg", new object[3] { prefix, name, suffix });
	}

	private static bool IsImagePath(string path)
	{
		return imageExtensions.Contains(Path.GetExtension(path), StringComparer.OrdinalIgnoreCase);
	}
}
