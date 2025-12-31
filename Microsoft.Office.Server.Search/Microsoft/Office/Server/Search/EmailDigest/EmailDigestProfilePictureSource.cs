using System;
using System.IO;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.EmailDigest;

internal class EmailDigestProfilePictureSource : Microsoft.Office.Server.Search.EmailDigest.IProfilePictureSource
{
	private const string ULSPrefix = "EmailDigestProfilePicture::";

	private const string DefaultPictureMime = "image/png";

	private readonly Microsoft.Office.Server.Search.EmailDigest.EmailDigestTenantCache tenantCache;

	private readonly SPServiceContext serviceContext;

	public EmailDigestProfilePictureSource(SPServiceContext serviceContext, Microsoft.Office.Server.Search.EmailDigest.EmailDigestTenantCache tenantCache)
	{
		this.serviceContext = serviceContext;
		this.tenantCache = tenantCache;
	}

	public Microsoft.Office.Server.Search.EmailDigest.UserPicture GetDocumentProfilePicture(string userEmail)
	{
		if (userEmail == null)
		{
			throw new ArgumentNullException("userEmail");
		}
		string mimeType = "image/png";
		ULS.SendTraceTag(7644123u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestProfilePicture::Get profile picture for user");
		if (tenantCache.UserPicturesCache.ContainsKey(userEmail))
		{
			ULS.SendTraceTag(7644124u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestProfilePicture::User profile picture found in cache for id {0}", tenantCache.UserPicturesCache[userEmail].Id);
			return tenantCache.UserPicturesCache[userEmail];
		}
		if (!string.IsNullOrEmpty(userEmail))
		{
			try
			{
				UserProfileManager userProfileManager = ProfileLoader.GetProfileLoader(serviceContext).GetUserProfileManager();
				UserProfile userProfileByEmail = userProfileManager.GetUserProfileByEmail(userEmail);
				string pictureUrl = userProfileByEmail.PictureUrl;
				if (pictureUrl != null)
				{
					using SPSite sPSite = new SPSite(userProfileManager.MySiteHostUrl);
					SPWeb rootWeb = sPSite.RootWeb;
					Uri uri = new Uri(pictureUrl);
					mimeType = SPUtility.GetMimeTypeFromExtension(Path.GetExtension(uri.LocalPath));
					ULS.SendTraceTag(7644125u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestProfilePicture::Mime type {0}", mimeType);
					SPFile file = rootWeb.GetFile(uri.AbsolutePath);
					if (file != null && file.Exists)
					{
						ULS.SendTraceTag(7644126u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestProfilePicture::Got profile picture's SPFile");
						using Stream stream = file.OpenBinaryStream();
						SPChunkedStream sPChunkedStream = new SPChunkedStream();
						if (stream != null)
						{
							stream.Position = 0L;
							stream.CopyTo(sPChunkedStream);
							sPChunkedStream.Position = 0L;
						}
						if (sPChunkedStream.Length > 0)
						{
							ULS.SendTraceTag(7644127u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestProfilePicture::Obtained stream of length {0}", sPChunkedStream.Length);
							return CreatePicture(sPChunkedStream, mimeType, userEmail);
						}
						ULS.SendTraceTag(7644128u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "EmailDigestProfilePicture::Got empty stream for user");
					}
					else
					{
						ULS.SendTraceTag(7644129u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestProfilePicture::Could not get profile picture's SPFile");
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7644130u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "EmailDigestProfilePicture::Checking user profile failed: {0}", ex);
			}
		}
		else
		{
			ULS.SendTraceTag(7644131u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestProfilePicture::User email not present. This is expected for non-user related tidbits");
		}
		ULS.SendTraceTag(7644160u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestProfilePicture::Could not get a profile picture from user profile or this is a non-user tidbit. Falling back to the default image");
		if (tenantCache.CachedDefaultUserProfilePictureStream != null && tenantCache.CachedDefaultUserProfilePictureStream.Length > 0)
		{
			ULS.SendTraceTag(7644161u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestProfilePicture::Found picture in cache");
		}
		else
		{
			ULS.SendTraceTag(7644162u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestProfilePicture::No picture in cache. Getting the picture from the library");
			tenantCache.CachedDefaultUserProfilePictureStream = Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.GetImageFromTemplateLibrary(UserProfileGlobal.PROFILEIMAGE_DEFAULT_SMALL, out mimeType);
		}
		return CreatePicture(tenantCache.CachedDefaultUserProfilePictureStream, mimeType, userEmail);
	}

	private Microsoft.Office.Server.Search.EmailDigest.UserPicture CreatePicture(Stream stream, string mimeType, string userEmail)
	{
		Guid guid = Guid.NewGuid();
		if (stream != null && stream.Length > 0)
		{
			ULS.SendTraceTag(7644163u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestProfilePicture::Creating user profile with id {0}, mimetype {1}, length {2}", guid, mimeType, stream.Length);
		}
		else
		{
			ULS.SendTraceTag(7644164u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "EmailDigestProfilePicture::Picture stream is null");
		}
		Microsoft.Office.Server.Search.EmailDigest.UserPicture userPicture = new Microsoft.Office.Server.Search.EmailDigest.UserPicture();
		userPicture.Data = stream;
		userPicture.Id = guid;
		userPicture.MimeType = mimeType;
		userPicture.Link = "cid:" + guid;
		Microsoft.Office.Server.Search.EmailDigest.UserPicture userPicture2 = userPicture;
		tenantCache.UserPicturesCache.Add(userEmail, userPicture2);
		return userPicture2;
	}
}
