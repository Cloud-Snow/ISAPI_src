using System;
using System.Collections;
using System.Collections.Specialized;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Social;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedAttachmentStore", ServerTypeId = "A35AFF9E-FA7C-4366-83CC-3EB9A13EECF5")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class SPMicrofeedAttachmentStore
{
	private UserProfile m_UserProfile;

	private SPServiceContext m_ServiceContext;

	private string m_MySiteHostUrl;

	internal static bool HiResImagesEnabled
	{
		get
		{
			object obj = SPFarm.Local.Properties["HiResFeedImagesEnabled"];
			if (obj != null)
			{
				try
				{
					return Convert.ToBoolean(obj, CultureInfo.InvariantCulture);
				}
				catch (FormatException)
				{
				}
				catch (InvalidCastException)
				{
				}
			}
			return false;
		}
	}

	internal static bool FileAttachmentsEnabled
	{
		get
		{
			object obj = SPFarm.Local.Properties["FeedFileAttachmentsEnabled"];
			if (obj != null)
			{
				try
				{
					return Convert.ToBoolean(obj, CultureInfo.InvariantCulture);
				}
				catch (FormatException)
				{
				}
				catch (InvalidCastException)
				{
				}
			}
			return false;
		}
	}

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
				m_MySiteHostUrl = GetMySiteHostUrl(UserProfile);
			}
			return m_MySiteHostUrl;
		}
	}

	[ClientCallable]
	public SPMicrofeedAttachmentStore()
		: this(null)
	{
	}

	public SPMicrofeedAttachmentStore(UserProfile profile)
		: this(profile, SPServiceContext.Current)
	{
	}

	public SPMicrofeedAttachmentStore(UserProfile profile, SPServiceContext context)
	{
		m_UserProfile = profile;
		m_ServiceContext = context;
	}

	[ClientCallable]
	public string[] PutImage(Stream imageData)
	{
		if (imageData == null)
		{
			throw new ArgumentNullException("imageData");
		}
		if (imageData.Length > Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxAttachmentSize)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Microfeed_ArgumentException_ImageTooLarge), "imageData");
		}
		using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = new Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext("SPMicrofeedAttachmentStore.PutImage", new Uri(MySiteHostUrl));
		if (sPS2SMonitoredAppExecutionContext.IsLocal)
		{
			try
			{
				string previewUrl;
				string text = PutImage(UserProfile, imageData, "img_XQJ3071_", out previewUrl);
				return new string[3]
				{
					text,
					GetAbsolutePreviewUrl(MySiteHostUrl, previewUrl),
					previewUrl
				};
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2368346u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedAttachmentStore.PutImage: Exception: {0}", ex.ToString());
				throw;
			}
		}
		MicrofeedAttachmentStore microfeedAttachmentStore = new MicrofeedAttachmentStore(sPS2SMonitoredAppExecutionContext.ClientContext);
		ClientArrayResult<string> clientArrayResult = microfeedAttachmentStore.PutImage(imageData);
		sPS2SMonitoredAppExecutionContext.ClientContext.ExecuteQuery();
		string[] value = clientArrayResult.Value;
		if (value != null && value.Length > 2)
		{
			value[1] = GetAbsolutePreviewUrl(MySiteHostUrl, value[2]);
		}
		return value;
	}

	[ClientCallable]
	public Stream GetImage(string imageUrl, string key = null, string iv = null)
	{
		if (string.IsNullOrEmpty(imageUrl))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "imageUrl");
		}
		using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = new Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext("SPMicrofeedAttachmentStore.GetImage", new Uri(MySiteHostUrl));
		if (sPS2SMonitoredAppExecutionContext.IsLocal)
		{
			try
			{
				return GetAttachment(m_ServiceContext, UserProfile, imageUrl, key, iv);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2368347u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedAttachmentStore.GetImage: Exception: {0}", ex.ToString());
				throw;
			}
		}
		MicrofeedAttachmentStore microfeedAttachmentStore = new MicrofeedAttachmentStore(sPS2SMonitoredAppExecutionContext.ClientContext);
		ClientResult<Stream> image = microfeedAttachmentStore.GetImage(imageUrl, key, iv);
		sPS2SMonitoredAppExecutionContext.ClientContext.ExecuteQuery();
		return LoadAndClose(image.Value);
	}

	[ClientCallable]
	public string[] PutFile(string originalFileName, Stream fileData)
	{
		if (fileData == null)
		{
			throw new ArgumentNullException("fileData");
		}
		if (fileData.Length > Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxAttachmentSize)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Microfeed_ArgumentException_FileTooLarge), "fileData");
		}
		using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = new Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext("SPMicrofeedAttachmentStore.PutFile", new Uri(MySiteHostUrl));
		if (sPS2SMonitoredAppExecutionContext.IsLocal)
		{
			try
			{
				string iconUrl;
				string text = PutFile(UserProfile, originalFileName, fileData, "doc_FHQ8329_", out iconUrl);
				return new string[3]
				{
					text,
					GetAbsolutePreviewUrl(MySiteHostUrl, iconUrl),
					iconUrl
				};
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2884430u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedAttachmentStore.PutFile: Exception: {0}", ex.ToString());
				throw;
			}
		}
		MicrofeedAttachmentStore microfeedAttachmentStore = new MicrofeedAttachmentStore(sPS2SMonitoredAppExecutionContext.ClientContext);
		ClientArrayResult<string> clientArrayResult = microfeedAttachmentStore.PutFile(originalFileName, fileData);
		sPS2SMonitoredAppExecutionContext.ClientContext.ExecuteQuery();
		string[] value = clientArrayResult.Value;
		if (value != null && value.Length > 2)
		{
			value[1] = GetAbsolutePreviewUrl(MySiteHostUrl, value[2]);
		}
		return value;
	}

	[ClientCallable]
	public SPMicrofeedLink PreProcessAttachment(SPMicrofeedLink link)
	{
		if (link == null)
		{
			throw new ArgumentNullException("link");
		}
		if (link.Href == null || !IsAttachmentUri(link.Href) || IsThumbnailUri(link.Href) || string.IsNullOrEmpty(link.Name))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Microfeed_ArgumentException_AttachmentInvalid), "link");
		}
		using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = new Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext("SPMicrofeedAttachmentStore.PreProcessAttachment", new Uri(MySiteHostUrl));
		if (sPS2SMonitoredAppExecutionContext.IsLocal)
		{
			try
			{
				return PreProcessAttachment(m_ServiceContext, UserProfile, link);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2884431u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedAttachmentStore.PreProcessAttachment: Exception: {0}", ex.ToString());
				throw;
			}
		}
		MicrofeedAttachmentStore microfeedAttachmentStore = new MicrofeedAttachmentStore(sPS2SMonitoredAppExecutionContext.ClientContext);
		ClientResult<MicrofeedLink> clientResult = microfeedAttachmentStore.PreProcessAttachment(SPMicrofeedLink.ToClient(link));
		sPS2SMonitoredAppExecutionContext.ClientContext.ExecuteQuery();
		return SPMicrofeedLink.ToServer(clientResult.Value);
	}

	[ClientCallable]
	public void DeletePreProcessedAttachment(Uri attachmentUri)
	{
		if (attachmentUri == null)
		{
			throw new ArgumentNullException("attachmentUri");
		}
		using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = new Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext("SPMicrofeedAttachmentStore.DeleteAttachment", new Uri(MySiteHostUrl));
		if (sPS2SMonitoredAppExecutionContext.IsLocal)
		{
			try
			{
				using SPSite sPSite = new SPSite(attachmentUri.AbsoluteUri);
				sPSite.RootWeb.GetListItem(attachmentUri.AbsoluteUri).Delete();
				return;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2884432u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedAttachmentStore.DeleteAttachment: Exception: {0}", ex.ToString());
				return;
			}
		}
		try
		{
			MicrofeedAttachmentStore microfeedAttachmentStore = new MicrofeedAttachmentStore(sPS2SMonitoredAppExecutionContext.ClientContext);
			microfeedAttachmentStore.DeletePreProcessedAttachment(attachmentUri.AbsoluteUri);
			sPS2SMonitoredAppExecutionContext.ClientContext.ExecuteQuery();
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2884433u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedAttachmentStore.DeleteAttachment: Exception: {0}", ex2.ToString());
		}
	}

	internal static string PutImage(UserProfile userProfile, Stream imageData, string fileNamePrefix, out string previewUrl, bool encryptOriginalImage = false)
	{
		string fileType = null;
		string baseUrl = null;
		string thumbnailUrl = null;
		string attachmentUrl = null;
		bool flag = true;
		string text = fileNamePrefix + userProfile.GenerateFileName(bCollision: false);
		string thumbnailFileName = text + ".jpg";
		string text2 = text + ".dat";
		string text3;
		string text4;
		using (imageData = Load(imageData))
		{
			using SymmetricAlgorithm symmetricAlgorithm = CreateCryptoAlgorithm();
			ICryptoTransform encryptor = symmetricAlgorithm.CreateEncryptor();
			try
			{
				Func<Stream, Stream> createEncryptionStream = (Stream stream2) => new CryptoStream(stream2, encryptor, CryptoStreamMode.Write);
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					string mySiteHostUrl = GetMySiteHostUrl(userProfile);
					Microsoft.Office.Server.UserProfiles.SafeSPFolderHandle folderHandle = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetOrCreatePictureFolder(mySiteHostUrl, ProfileType.User, createIfNotFound: true, forFeedAttachment: true);
					try
					{
						Bitmap bitmap = new Bitmap(imageData, useIcm: true);
						try
						{
							if (!ValidateImage(bitmap))
							{
								throw new ArgumentException(StringResourceManager.GetString(LocStringId.Microfeed_ArgumentException_ImageInvalid), "imageData");
							}
							fileType = GetExtensionForImageFormat(bitmap.RawFormat);
							Microsoft.Office.Server.UserProfiles.Helpers.RunWithAllowUnsafeUpdates(folderHandle.Folder.ParentWeb, delegate
							{
								SPFile sPFile2 = Microsoft.Office.Server.UserProfiles.UserProfilePhotos.CreateThumbnail(bitmap, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.LargeThumbnailSize, Microsoft.Office.Server.UserProfiles.UserProfilePhotos.LargeThumbnailSize, folderHandle.Folder, thumbnailFileName, createEncryptionStream);
								thumbnailUrl = sPFile2.Url.Replace(thumbnailFileName, fileNamePrefix + ".jpg");
								attachmentUrl = thumbnailUrl;
								baseUrl = UrlUtility.EnsureTrailingSlash(mySiteHostUrl);
							});
						}
						finally
						{
							if (bitmap != null)
							{
								((IDisposable)bitmap).Dispose();
							}
						}
						imageData.Position = 0L;
					}
					finally
					{
						if (folderHandle != null)
						{
							((IDisposable)folderHandle).Dispose();
						}
					}
				});
				if (HiResImagesEnabled)
				{
					using Microsoft.Office.Server.UserProfiles.SafeSPFolderHandle safeSPFolderHandle = GetOrCreateTempAttachmentFolder(userProfile);
					if (safeSPFolderHandle != null)
					{
						try
						{
							SPFile sPFile;
							if (!encryptOriginalImage)
							{
								sPFile = safeSPFolderHandle.Folder.Files.Add(text2, imageData, overwrite: true);
							}
							else
							{
								using Stream stream = new MemoryStream();
								using (Stream destination = createEncryptionStream(new Microsoft.Office.Server.Microfeed.NoCloseStream(stream)))
								{
									imageData.CopyTo(destination);
								}
								stream.Position = 0L;
								sPFile = safeSPFolderHandle.Folder.Files.Add(text2, stream, overwrite: true);
							}
							attachmentUrl = sPFile.Url.Replace(text2, fileNamePrefix + ".dat");
							baseUrl = UrlUtility.EnsureTrailingSlash(sPFile.Web.Url);
							flag = false;
						}
						catch (Exception ex)
						{
							ULS.SendTraceTag(2959169u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedAttachmentStore.PutImage: Exception: {0}", ex.ToString());
							throw;
						}
					}
				}
			}
			finally
			{
				if (encryptor != null)
				{
					encryptor.Dispose();
				}
			}
			text3 = HttpServerUtility.UrlTokenEncode(symmetricAlgorithm.Key);
			text4 = HttpServerUtility.UrlTokenEncode(symmetricAlgorithm.IV);
		}
		previewUrl = string.Format(CultureInfo.InvariantCulture, "_api/SP.Social.SocialFeedManager/GetPreviewImage?url='{0}'&key='{1}'&iv='{2}'", new object[3] { thumbnailUrl, text3, text4 });
		string format = ((flag || encryptOriginalImage) ? "{0}{1}?attachment=true&type={2}&key={3}&iv={4}" : "{0}{1}?attachment=true&type={2}");
		return string.Format(CultureInfo.InvariantCulture, format, baseUrl, attachmentUrl, flag ? "thumb" : fileType, text3, text4);
	}

	internal static Stream GetAttachment(SPServiceContext serviceContext, UserProfile userProfile, string attachmentUrl, string key, string iv)
	{
		UriBuilder attachmentUri = new UriBuilder(attachmentUrl);
		string fileNameWithoutExtension = Path.GetFileNameWithoutExtension(attachmentUri.Path);
		string extension = Path.GetExtension(attachmentUri.Path);
		NameValueCollection nameValueCollection = ParseQueryString(attachmentUri.Query);
		string text = nameValueCollection["type"];
		bool flag = string.IsNullOrEmpty(text) || text.Equals("thumb", StringComparison.OrdinalIgnoreCase);
		if (string.IsNullOrEmpty(key) || string.IsNullOrEmpty(iv))
		{
			key = nameValueCollection["key"];
			iv = nameValueCollection["iv"];
		}
		attachmentUri.Path = attachmentUri.Path.Replace(fileNameWithoutExtension + extension, fileNameWithoutExtension + userProfile.GenerateFileName(bCollision: false) + extension);
		if (!flag)
		{
			return LoadFile(serviceContext, attachmentUrl, attachmentUri.ToString(), key, iv);
		}
		Stream stream = null;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			stream = LoadFile(serviceContext, GetMySiteHostUrl(userProfile), attachmentUri.ToString(), key, iv);
		});
		return stream;
	}

	internal static string PutFile(UserProfile userProfile, string originalFileName, Stream fileData, string fileNamePrefix, out string iconUrl)
	{
		string text = fileNamePrefix + userProfile.GenerateFileName(bCollision: false);
		string text2 = text + ".dat";
		if (FileAttachmentsEnabled)
		{
			using (Microsoft.Office.Server.UserProfiles.SafeSPFolderHandle safeSPFolderHandle = GetOrCreateTempAttachmentFolder(userProfile))
			{
				if (safeSPFolderHandle == null)
				{
					throw new MicrofeedException(SPMicrofeedStatusCode.InsufficientPermissions);
				}
				SPFile sPFile = safeSPFolderHandle.Folder.Files.Add(text2, fileData, overwrite: true);
				string text3 = sPFile.Url.Replace(text2, fileNamePrefix + ".dat");
				string text4 = UrlUtility.EnsureTrailingSlash(SPUtility.ContextLayoutsFolder) + "images/";
				iconUrl = text4 + GetIconName(sPFile.Web, originalFileName, string.Empty, IconSize.Size32);
				string text5 = UrlUtility.EnsureTrailingSlash(sPFile.Web.Url);
				return string.Format(CultureInfo.InvariantCulture, "{0}{1}?attachment=true&type=file", new object[2] { text5, text3 });
			}
		}
		throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorFeatureDisabled);
	}

	internal static string GetIconName(SPWeb web, string fileName, string progId, IconSize size)
	{
		string text = SPUtility.MapToIcon(web, fileName, progId, size);
		if (!ImageExists(text))
		{
			return SPUtility.MapToIcon(web, "dummy", string.Empty, size);
		}
		return text;
	}

	internal static string GetAbsolutePreviewUrl(string mySiteHostUrl, string previewUrl)
	{
		string strUrl = mySiteHostUrl;
		SPContext current = SPContext.Current;
		if (current != null && current.Web != null)
		{
			strUrl = current.Web.Url;
		}
		return UrlUtility.EnsureTrailingSlash(strUrl) + previewUrl;
	}

	internal static bool IsAttachmentUri(Uri uri)
	{
		return uri.AbsoluteUri.Contains("?attachment=true");
	}

	internal static bool IsThumbnailUri(Uri uri)
	{
		NameValueCollection nameValueCollection = ParseQueryString(uri.Query);
		string text = nameValueCollection["type"];
		if (!string.IsNullOrEmpty(text))
		{
			return text.Equals("thumb", StringComparison.OrdinalIgnoreCase);
		}
		return true;
	}

	internal static SPMicrofeedLink PreProcessAttachment(SPServiceContext serviceContext, UserProfile userProfile, SPMicrofeedLink link)
	{
		NameValueCollection nameValueCollection = ParseQueryString(link.Href.Query);
		string text = nameValueCollection["type"];
		bool flag = link.LinkType == SPMicrofeedLinkType.Image;
		string text2 = UrlUtility.ConvertToLegalFileName(link.Name, '_');
		string fileNameWithoutExtension = Path.GetFileNameWithoutExtension(text2);
		string extension = (flag ? text : Path.GetExtension(text2));
		byte[] attachmentBytes;
		using (BinaryReader binaryReader = new BinaryReader(GetAttachment(serviceContext, userProfile, link.Href.AbsoluteUri, null, null)))
		{
			attachmentBytes = binaryReader.ReadBytes(checked((int)binaryReader.BaseStream.Length));
		}
		SPSite personalSite = userProfile.PersonalSite;
		if (personalSite != null)
		{
			using (personalSite)
			{
				SPListItem sPListItem = SaveAttachment(personalSite.RootWeb, attachmentBytes, fileNameWithoutExtension, extension, flag);
				if (sPListItem == null)
				{
					throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToAttachPicture);
				}
				string text3 = UrlUtility.EnsureTrailingSlash(personalSite.RootWeb.Url) + sPListItem.Url;
				SPMicrofeedLink sPMicrofeedLink;
				if (flag)
				{
					sPMicrofeedLink = SPMicrofeedLink.Clone(link);
					sPMicrofeedLink.ContentUri = new Uri(MBUtilities.SerializeUrlForStorage(text3));
				}
				else
				{
					SPSocialAttachment sPSocialAttachment = Microsoft.Office.Server.Social.SPSocialLinkPreviewManager.GeneratePreview(new Uri(text3));
					if (sPSocialAttachment != null)
					{
						sPSocialAttachment.Name = text2;
						sPMicrofeedLink = sPSocialAttachment.ToMicrofeedLink();
					}
					else
					{
						sPMicrofeedLink = SPMicrofeedLink.Clone(link);
						SPMicrofeedLink sPMicrofeedLink2 = sPMicrofeedLink;
						Uri contentUri = (sPMicrofeedLink.Href = new Uri(MBUtilities.SerializeUrlForStorage(text3)));
						sPMicrofeedLink2.ContentUri = contentUri;
					}
				}
				return sPMicrofeedLink;
			}
		}
		throw new MicrofeedException(SPMicrofeedStatusCode.InsufficientPermissions);
	}

	internal static SPListItem SaveAttachment(SPWeb web, byte[] attachmentBytes, string baseFileName, string extension, bool isImage)
	{
		SPFolder orCreateAttachmentFolder = GetOrCreateAttachmentFolder(web, isImage);
		if (orCreateAttachmentFolder != null)
		{
			try
			{
				string text = Guid.NewGuid().ToString();
				Hashtable hashtable = new Hashtable();
				hashtable.Add("mfAttachmentId", text);
				Hashtable properties = hashtable;
				string uniqueFileName = GetUniqueFileName(orCreateAttachmentFolder.Files, baseFileName, extension);
				SPFile sPFile = orCreateAttachmentFolder.Files.Add(uniqueFileName, attachmentBytes, properties, overwrite: false);
				if (sPFile != null)
				{
					if (sPFile.Exists && sPFile.Item != null)
					{
						return sPFile.Item;
					}
					SPQuery sPQuery = new SPQuery();
					sPQuery.Query = "<Where><Eq><FieldRef Name='FileLeafRef'/><Value Type='File'>" + uniqueFileName + "</Value></Eq></Where><OrderBy><FieldRef Name='Created' Ascending='FALSE'/></OrderBy>";
					sPQuery.Folder = orCreateAttachmentFolder;
					sPQuery.ViewAttributes = "Scope='Recursive'";
					SPQuery query = sPQuery;
					SPListItemCollection items = orCreateAttachmentFolder.Item.ParentList.GetItems(query);
					foreach (SPListItem item2 in items)
					{
						if ((string)item2.Properties["mfAttachmentId"] == text)
						{
							SPListItem item = item2.File.ParentFolder.Item;
							if (!string.IsNullOrEmpty(item.ProgId) && VideoUtility.IsVideoSet(item.ProgId))
							{
								return item;
							}
							ULS.SendTraceTag(2884434u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedAttachmentStore.SaveAttachment: A non-video attachment was moved unexpectedly.");
							return item2.File.ParentFolder.Item;
						}
					}
					ULS.SendTraceTag(2884435u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedAttachmentStore.SaveAttachment: Attachment saved but unavailable.");
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2959170u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedAttachmentStore.SaveAttachment: Exception: {0}", ex.ToString());
				throw;
			}
		}
		return null;
	}

	internal static Microsoft.Office.Server.Microfeed.SPMicrofeedThumbnailInfo CreateThumbnail(byte[] imageBytes, int minSize, int maxSize, ImageFormat format)
	{
		using MemoryStream stream = new MemoryStream(imageBytes);
		Image originalImage = Image.FromStream(stream, useEmbeddedColorManagement: true, validateImageData: true);
		return CreateThumbnail(originalImage, minSize, maxSize, format);
	}

	internal static Microsoft.Office.Server.Microfeed.SPMicrofeedThumbnailInfo CreateThumbnail(Image originalImage, int minSize, int maxSize, ImageFormat format)
	{
		if (!TryGetThumbnailSize(originalImage, minSize, maxSize, out var thumbnailSize))
		{
			return new Microsoft.Office.Server.Microfeed.SPMicrofeedThumbnailInfo(Microsoft.Office.Server.Microfeed.SPMicrofeedThumbnailStatus.OriginalImageTooSmall, originalImage, null, Size.Empty);
		}
		if (thumbnailSize == originalImage.Size && originalImage.RawFormat.Equals(format))
		{
			return new Microsoft.Office.Server.Microfeed.SPMicrofeedThumbnailInfo(Microsoft.Office.Server.Microfeed.SPMicrofeedThumbnailStatus.SameAsOriginalImage, originalImage, null, thumbnailSize);
		}
		using Bitmap bitmap = new Bitmap(thumbnailSize.Width, thumbnailSize.Height);
		try
		{
			using (Graphics graphics = Graphics.FromImage(bitmap))
			{
				graphics.CompositingMode = CompositingMode.SourceCopy;
				graphics.CompositingQuality = CompositingQuality.HighQuality;
				graphics.InterpolationMode = InterpolationMode.HighQualityBicubic;
				graphics.DrawImage(originalImage, 0, 0, thumbnailSize.Width, thumbnailSize.Height);
			}
			using MemoryStream memoryStream = new MemoryStream();
			bitmap.Save(memoryStream, format);
			return new Microsoft.Office.Server.Microfeed.SPMicrofeedThumbnailInfo(Microsoft.Office.Server.Microfeed.SPMicrofeedThumbnailStatus.Created, originalImage, memoryStream.ToArray(), thumbnailSize);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2959171u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedAttachmentStore.CreateThumbnail: Exception: {0}", ex.ToString());
			throw;
		}
	}

	internal static string GetExtensionForImageFormat(ImageFormat format)
	{
		if (format.Equals(ImageFormat.Jpeg))
		{
			return "jpg";
		}
		if (format.Equals(ImageFormat.Png))
		{
			return "png";
		}
		if (format.Equals(ImageFormat.Bmp))
		{
			return "bmp";
		}
		ULS.SendTraceTag(2884436u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedAttachmentStore.GetExtensionForImageFormat: Unexpected image format: {0}", format);
		throw new ArgumentException(StringResourceManager.GetString(LocStringId.Microfeed_ArgumentException_ImageInvalid), "format");
	}

	private static string GetMySiteHostUrl(UserProfile userProfile)
	{
		return Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetMySitePortalUrl(userProfile, string.Empty, layouts: false);
	}

	private static bool ValidateImage(Image image)
	{
		if (image.Width < 1 || image.Height < 1)
		{
			return false;
		}
		ImageFormat rawFormat = image.RawFormat;
		if (!rawFormat.Equals(ImageFormat.Jpeg) && !rawFormat.Equals(ImageFormat.Png) && !rawFormat.Equals(ImageFormat.Bmp))
		{
			return false;
		}
		return true;
	}

	private static Microsoft.Office.Server.UserProfiles.SafeSPFolderHandle GetOrCreateTempAttachmentFolder(UserProfile userProfile)
	{
		string text = StringResourceManager.GetString("UserProfile_FeedAttachments_FolderName");
		try
		{
			SPSite sPSite = userProfile.PersonalSite;
			if (sPSite != null)
			{
				try
				{
					SPList sPList = sPSite.RootWeb.Lists[text];
					if (sPList.BaseTemplate == SPListTemplateType.DocumentLibrary)
					{
						SPFolder rootFolder = sPList.RootFolder;
						sPSite = null;
						return new Microsoft.Office.Server.UserProfiles.SafeSPFolderHandle(rootFolder);
					}
				}
				catch (ArgumentException)
				{
					Guid uniqueID = sPSite.RootWeb.Lists.Add(text, null, SPListTemplateType.DocumentLibrary);
					SPList sPList2 = sPSite.RootWeb.Lists[uniqueID];
					sPList2.BreakRoleInheritance(copyRoleAssignments: false);
					sPList2.Hidden = true;
					sPList2.Update();
					SPFolder rootFolder2 = sPList2.RootFolder;
					sPSite = null;
					return new Microsoft.Office.Server.UserProfiles.SafeSPFolderHandle(rootFolder2);
				}
				finally
				{
					sPSite?.Close();
				}
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2959172u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedAttachmentStore.GetOrCreateTempAttachmentFolder: Exception: {0}", ex2.ToString());
			throw;
		}
		return null;
	}

	private static SPFolder GetOrCreateAttachmentFolder(SPWeb web, bool forImage)
	{
		try
		{
			string text = StringResourceManager.GetString("UserProfile_NewsfeedAttachments_FolderName");
			if (web.WebTemplateId == 21)
			{
				try
				{
					SPList list = web.GetList(UrlUtility.EnsureTrailingSlash(web.Url) + "Documents");
					if (list.BaseTemplate == SPListTemplateType.MySiteDocumentLibrary)
					{
						try
						{
							string localizedString = SPUtility.GetLocalizedString("$Resources:spscore,PeopleFeatures_SharedWithEveryoneFolderName", null, web.Language);
							SPFolder sPFolder = list.RootFolder.SubFolders[localizedString];
							try
							{
								return sPFolder.SubFolders[text];
							}
							catch (ArgumentException)
							{
								return sPFolder.SubFolders.Add(text);
							}
						}
						catch (ArgumentException)
						{
							ULS.SendTraceTag(2959173u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedAttachmentStore.GetOrCreateOriginalImageFolder: The public folder does not exist.");
						}
					}
				}
				catch (FileNotFoundException)
				{
					ULS.SendTraceTag(2959174u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedAttachmentStore.GetOrCreateOriginalImageFolder: The personal document library does not exist.");
				}
			}
			else if (web.WebTemplateId == 1)
			{
				try
				{
					SPList list2 = web.GetList(UrlUtility.EnsureTrailingSlash(web.Url) + (forImage ? "SiteAssets" : "Shared Documents"));
					if (list2.BaseTemplate == SPListTemplateType.DocumentLibrary)
					{
						try
						{
							return list2.RootFolder.SubFolders[text];
						}
						catch (ArgumentException)
						{
							return list2.RootFolder.SubFolders.Add(text);
						}
					}
				}
				catch (FileNotFoundException)
				{
					ULS.SendTraceTag(2959175u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedAttachmentStore.GetOrCreateOriginalImageFolder: The site asset library does not exist.");
				}
			}
		}
		catch (Exception ex6)
		{
			ULS.SendTraceTag(2959176u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedAttachmentStore.GetOrCreateOriginalImageFolder: Exception: {0}", ex6.ToString());
			throw;
		}
		return null;
	}

	private static string GetUniqueFileName(SPFileCollection fileCollection, string baseFileName, string extension)
	{
		string text = Path.ChangeExtension(baseFileName, extension);
		int num = 0;
		while (FileExists(fileCollection, text))
		{
			text = Path.ChangeExtension(baseFileName + "_" + num, extension);
			num = checked(num + 1);
		}
		return text;
	}

	private static bool FileExists(SPFileCollection fileCollection, string fileName)
	{
		try
		{
			return fileCollection[fileName].Exists;
		}
		catch (ArgumentException)
		{
		}
		return false;
	}

	private static bool ImageExists(string name)
	{
		return System.IO.File.Exists(Path.Combine(SPUtility.GetCurrentGenericSetupPath("template\\images"), name));
	}

	private static NameValueCollection ParseQueryString(string queryString)
	{
		NameValueCollection nameValueCollection = new NameValueCollection(StringComparer.OrdinalIgnoreCase);
		if (!string.IsNullOrEmpty(queryString))
		{
			string[] array = queryString.Split('?', '&');
			foreach (string text in array)
			{
				int num = text.IndexOf('=');
				if (num > 0)
				{
					string name = SPHttpUtility.UrlKeyValueDecode(text.Substring(0, num));
					string value = SPHttpUtility.UrlKeyValueDecode(text.Substring(checked(num + 1)));
					nameValueCollection.Add(name, value);
				}
			}
		}
		return nameValueCollection;
	}

	private static SymmetricAlgorithm CreateCryptoAlgorithm(string key, string iv)
	{
		SymmetricAlgorithm symmetricAlgorithm = CreateCryptoAlgorithm();
		try
		{
			symmetricAlgorithm.Key = HttpServerUtility.UrlTokenDecode(key);
			symmetricAlgorithm.IV = HttpServerUtility.UrlTokenDecode(iv);
			return symmetricAlgorithm;
		}
		catch (Exception ex)
		{
			symmetricAlgorithm.Dispose();
			ULS.SendTraceTag(2959177u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedAttachmentStore.CreateCryptoAlgorithm: Exception: {0}", ex.ToString());
			throw;
		}
	}

	private static SymmetricAlgorithm CreateCryptoAlgorithm()
	{
		SymmetricAlgorithm symmetricAlgorithm = Aes.Create();
		try
		{
			symmetricAlgorithm.KeySize = 128;
			symmetricAlgorithm.Mode = CipherMode.CBC;
			symmetricAlgorithm.Padding = PaddingMode.PKCS7;
			return symmetricAlgorithm;
		}
		catch (Exception ex)
		{
			symmetricAlgorithm.Dispose();
			ULS.SendTraceTag(2959178u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedAttachmentStore.CreateCryptoAlgorithm: Exception: {0}", ex.ToString());
			throw;
		}
	}

	private static Stream LoadFile(SPServiceContext serviceContext, string siteUrl, string fileUrl, string key, string iv)
	{
		using SPSite sPSite = new SPSite(siteUrl);
		Microsoft.Office.Server.Social.SPSocialUtil.EnforceTenantCompatibility(serviceContext, sPSite, throwIfIncompatible: true);
		using Stream stream = sPSite.RootWeb.GetListItem(fileUrl).File.OpenBinaryStream();
		if (string.IsNullOrEmpty(key) || string.IsNullOrEmpty(iv))
		{
			return LoadAndClose(stream);
		}
		try
		{
			using SymmetricAlgorithm symmetricAlgorithm = CreateCryptoAlgorithm(key, iv);
			using ICryptoTransform transform = symmetricAlgorithm.CreateDecryptor();
			return LoadAndClose(new CryptoStream(stream, transform, CryptoStreamMode.Read));
		}
		catch (CryptographicException)
		{
			throw new MicrofeedException(SPMicrofeedStatusCode.InsufficientPermissions);
		}
	}

	private static MemoryStream LoadAndClose(Stream stream)
	{
		using (stream)
		{
			return Load(stream);
		}
	}

	private static MemoryStream Load(Stream stream)
	{
		if (stream != null)
		{
			MemoryStream memoryStream = new MemoryStream();
			try
			{
				stream.CopyTo(memoryStream);
				memoryStream.Position = 0L;
				return memoryStream;
			}
			catch (Exception ex)
			{
				memoryStream.Dispose();
				ULS.SendTraceTag(2959179u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedAttachmentStore.Load: Exception: {0}", ex.ToString());
				throw;
			}
		}
		return null;
	}

	private static bool TryGetThumbnailSize(Image originalImage, int minSize, int maxSize, out Size thumbnailSize)
	{
		double num = (double)originalImage.Height / (double)originalImage.Width;
		checked
		{
			if (originalImage.Width > originalImage.Height)
			{
				if (originalImage.Width >= minSize)
				{
					if (originalImage.Width <= maxSize)
					{
						thumbnailSize = originalImage.Size;
					}
					else
					{
						thumbnailSize = new Size(maxSize, Math.Max(1, (int)Math.Round((double)maxSize * num)));
					}
					return true;
				}
			}
			else if (originalImage.Height >= minSize)
			{
				if (originalImage.Height <= maxSize)
				{
					thumbnailSize = originalImage.Size;
				}
				else
				{
					thumbnailSize = new Size(Math.Max(1, (int)Math.Round((double)maxSize / num)), maxSize);
				}
				return true;
			}
			thumbnailSize = Size.Empty;
			return false;
		}
	}
}
