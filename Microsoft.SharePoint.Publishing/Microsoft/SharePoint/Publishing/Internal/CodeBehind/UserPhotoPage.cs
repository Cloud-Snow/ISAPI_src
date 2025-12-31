using System;
using System.Globalization;
using System.IO;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Social;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

public class UserPhotoPage : LayoutsPageBase
{
	private static class RequestedSize
	{
		public const string Small = "S";

		public const string Medium = "M";

		public const string Large = "L";
	}

	private static class RequestedDefault
	{
		public const string User = "USER";

		public const string Site = "SITE";

		public const string SquareSite = "SQUARESITE";

		public const string None = "NONE";
	}

	private bool isOwnPicture;

	internal static DateTime DefaultModifiedDateTime => PictureHttpModule.expiredDate;

	internal static DateTime DefaultErrorRecordedDateTime => PictureHttpModule.expiredDate;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		string text = null;
		string text2 = null;
		try
		{
			using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
			{
				bool flag = false;
				text = HttpUtility.UrlDecode(base.Request.QueryString["Size"]);
				text2 = HttpUtility.UrlDecode(base.Request.QueryString["Default"]);
				string text3 = HttpUtility.UrlDecode(base.Request.QueryString["AccountName"]);
				string text4 = HttpUtility.UrlDecode(base.Request.QueryString["UserName"]);
				string text5 = HttpUtility.UrlDecode(base.Request.QueryString["URL"]);
				string accountNameOrEmail = string.Empty;
				ULS.SendTraceTag(2208645u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "UserPhoto.aspx: Request received: AccountName={0}, Size={1}, URL={2}, Default={3}", text3, text, text5, text2);
				if (string.IsNullOrEmpty(text3) && !string.IsNullOrEmpty(text4))
				{
					using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("ProfileResolvePrincipal", 0u, 0u, 0u);
					SPPrincipalInfo sPPrincipalInfo = SPUtility.ResolvePrincipal(SPContext.Current.Web, text4, SPPrincipalType.User, SPPrincipalSource.MembershipProvider, null, inputIsEmailOnly: false);
					if (sPPrincipalInfo != null)
					{
						text4 = sPPrincipalInfo.LoginName;
						sPReliabilityMonitor.Success();
						accountNameOrEmail = text4;
					}
					else
					{
						ULS.SendTraceTag(8241231u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Cannot resolve principal in UserPhoto.aspx.OnLoad");
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8241232u), new Exception("Failed to resolve principal in UserPhoto.aspx.OnLoad."));
					}
				}
				else
				{
					accountNameOrEmail = text3;
				}
				if (string.IsNullOrEmpty(text))
				{
					text = "M";
				}
				string accountName = string.Empty;
				string pictureUrl = string.Empty;
				string userGuid = string.Empty;
				UserProfile userProfile = null;
				bool isOAuthRequest = SPS2SAppContext.IsOAuthRequest;
				if (!isOAuthRequest)
				{
					userProfile = TryGetProfileByAccountNameOrEmail(accountNameOrEmail, out accountName, out pictureUrl, out userGuid);
				}
				if (userProfile == null)
				{
					if (isOAuthRequest)
					{
						HandleAppRequest(text5, text, text2);
						flag = true;
					}
					else
					{
						if (!TryStreamRequestedUrlToResponse(text5))
						{
							StreamDefaultPictureToResponse(text, text2);
						}
						flag = true;
					}
				}
				else
				{
					if (PeopleManager.IsPersonCurrentUser(userProfile))
					{
						isOwnPicture = true;
					}
					if (string.IsNullOrEmpty(pictureUrl))
					{
						if (isOwnPicture)
						{
							pictureUrl = PictureHttpModule.SetDefaultPictureForUser(accountName);
							ULS.SendTraceTag(2208646u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: Copied default photo for user {0} and will return photo", userGuid);
						}
						else
						{
							StreamDefaultPictureToResponse(text, text2);
							flag = true;
						}
					}
					else
					{
						ULS.SendTraceTag(2208647u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "UserPhoto.aspx: Found requested user photo for user {0}", userGuid);
					}
					if (!string.IsNullOrEmpty(pictureUrl))
					{
						flag = StreamUserPhotoToResponse(pictureUrl, text);
					}
				}
				if (!flag)
				{
					ULS.SendTraceTag(2208649u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "UserPhoto.aspx: Failed to return any stream to the client, falling back to placeholder");
					StreamDefaultPictureToResponse(text, text2);
				}
			}
		}
		catch (UnauthorizedAccessException ex)
		{
			ULS.SendTraceTag(2482969u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: Returning placeholder image due to UnauthorizedAccessException: {0}", ex.ToString());
			StreamDefaultPictureToResponse(text, text2);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2208650u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "UserPhoto.aspx: Unhandled exception: {0}", ex2.ToString());
			StreamDefaultPictureToResponse(text, text2);
		}
	}

	protected override void TryToRedirectMobileAccess()
	{
	}

	private void HandleAppRequest(string requestedUrl, string requestedSize, string requestedDefault)
	{
		bool flag = false;
		ULS.SendTraceTag(2762755u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: Suppressing app principal to retrieve user photo from Profile Pictures folder");
		using (SPSecurity.CreateAppPrincipalSuppressionScope())
		{
			UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.Current, IgnoreUserPrivacy: false, backwardCompatible: false);
			string mySiteHostUrl = userProfileManager.MySiteHostUrl;
			using SPSite sPSite = new SPSite(mySiteHostUrl);
			using SPSite sPSite2 = new SPSite(requestedUrl);
			if (sPSite.ID == sPSite2.ID)
			{
				string text = SPUrlUtility.CombineUrl(PictureHttpModule.GetUserPhotosLibraryServerRelativeUrl(sPSite), UserProfileGlobal.GetImportPhotoFolderName(sPSite.RootWeb.Locale));
				Uri uri = new Uri(requestedUrl);
				string text2 = HttpUtility.UrlDecode(uri.AbsolutePath);
				ULS.SendTraceTag(2762756u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: Comparing to path of Profile Pictures folder at {0} to requested picture at {1}", text, text2);
				if (text2.StartsWith(text, StringComparison.OrdinalIgnoreCase))
				{
					if (TryStreamRequestedUrlToResponse(requestedUrl))
					{
						flag = true;
					}
				}
				else
				{
					ULS.SendTraceTag(2762757u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: Requested photo was not in Profile Pictures folder, returning placeholder image instead");
				}
			}
			else
			{
				ULS.SendTraceTag(2762758u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: Requested photo was not in My Site host, returning placeholder image instead");
			}
		}
		if (!flag)
		{
			StreamDefaultPictureToResponse(requestedSize, requestedDefault);
			flag = true;
		}
	}

	private static void EnforceTenantCompatibilityPrecheck(string requestedUrl)
	{
		SPSite sPSite = null;
		try
		{
			sPSite = new SPSite(requestedUrl);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7975705u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: SPSite at requested url {0} could not be loaded. {1}", requestedUrl, ex.ToString());
		}
		if (sPSite == null)
		{
			return;
		}
		try
		{
			SPSocialUtil.EnforceTenantCompatibility(SPServiceContext.Current, sPSite, throwIfIncompatible: true);
		}
		catch (UnauthorizedAccessException)
		{
			ULS.SendTraceTag(7975706u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: Subscription Precheck failed for requested url {0}, SiteId = {1}", requestedUrl, sPSite.ID.ToString());
			throw;
		}
		finally
		{
			sPSite.Dispose();
			sPSite = null;
		}
	}

	private bool StreamUserPhotoToResponse(string pictureUrl, string requestedSize)
	{
		bool result = false;
		pictureUrl = requestedSize.ToUpperInvariant() switch
		{
			"S" => UserProfileGlobal.GetSmallThumbnailUrl(pictureUrl), 
			"L" => UserProfileGlobal.GetLargeThumbnailUrl(pictureUrl), 
			_ => UserProfileGlobal.GetMediumThumbnailUrl(pictureUrl), 
		};
		EnforceTenantCompatibilityPrecheck(pictureUrl);
		Uri uri = new Uri(pictureUrl);
		using (SPS2SAppExecutionContext sPS2SAppExecutionContext = new SPS2SAppExecutionContext(uri))
		{
			sPS2SAppExecutionContext.UseAuthorityOnlyRouting = true;
			if (sPS2SAppExecutionContext.IsLocal)
			{
				SPSite site = sPS2SAppExecutionContext.Site;
				SPSocialUtil.EnforceTenantCompatibility(SPServiceContext.Current, site, throwIfIncompatible: true);
				PictureHttpModule pictureHttpModule = new PictureHttpModule(HttpContext.Current);
				string localPath = uri.LocalPath;
				SPWeb web = sPS2SAppExecutionContext.Web;
				pictureHttpModule.ProcessPictureRequest(localPath, web);
				result = StreamUrlToResponse(pictureUrl, web);
			}
			else
			{
				result = StreamUrlToResponse(pictureUrl, sPS2SAppExecutionContext);
			}
		}
		return result;
	}

	private bool TryStreamRequestedUrlToResponse(string requestedUrl)
	{
		bool result = false;
		try
		{
			if (!string.IsNullOrEmpty(requestedUrl))
			{
				EnforceTenantCompatibilityPrecheck(requestedUrl);
				using SPS2SAppExecutionContext sPS2SAppExecutionContext = new SPS2SAppExecutionContext(new Uri(requestedUrl));
				sPS2SAppExecutionContext.UseAuthorityOnlyRouting = true;
				if (sPS2SAppExecutionContext.IsLocal)
				{
					SPSite site = sPS2SAppExecutionContext.Site;
					SPSocialUtil.EnforceTenantCompatibility(SPServiceContext.Current, site, throwIfIncompatible: true);
					SPWeb web = sPS2SAppExecutionContext.Web;
					result = StreamUrlToResponse(requestedUrl, web);
				}
				else
				{
					result = StreamUrlToResponse(requestedUrl, sPS2SAppExecutionContext);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2471889u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: Photo at requested url {0} could not be returned: {1}", requestedUrl, ex.ToString());
			result = false;
		}
		return result;
	}

	private bool StreamUrlToResponse(string url, SPWeb web)
	{
		bool result = false;
		try
		{
			Uri uri = new Uri(url);
			SPFile file = web.GetFile(uri.AbsolutePath);
			if (file != null && file.Exists)
			{
				string mimeTypeFromExtension = SPUtility.GetMimeTypeFromExtension(Path.GetExtension(uri.LocalPath));
				StreamFileToResponse(file, mimeTypeFromExtension);
				ULS.SendTraceTag(2208648u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "UserPhoto.aspx: Successfully streamed local photo to client");
				result = true;
			}
			else
			{
				ULS.SendTraceTag(4571667u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: Photo at local url {0} was null or did not exist", url);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2762759u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: Photo at local url {0} could not be returned: {1}", url, ex.ToString());
			result = false;
		}
		return result;
	}

	private bool StreamUrlToResponse(string url, SPS2SAppExecutionContext ctx)
	{
		bool result = false;
		try
		{
			using ClientContext clientContext = ctx.ClientContext;
			Uri uri = new Uri(url);
			Microsoft.SharePoint.Client.File fileByServerRelativeUrl = clientContext.Web.GetFileByServerRelativeUrl(uri.AbsolutePath);
			ClientResult<Stream> clientResult = fileByServerRelativeUrl.OpenBinaryStream();
			clientContext.Load(fileByServerRelativeUrl, (Microsoft.SharePoint.Client.File f) => f.ETag, (Microsoft.SharePoint.Client.File f) => f.Exists);
			clientContext.ExecuteQuery();
			using Stream stream = clientResult.Value;
			if (fileByServerRelativeUrl.Exists)
			{
				string eTag = fileByServerRelativeUrl.ETag;
				if (!string.IsNullOrEmpty(eTag))
				{
					base.Response.Cache.SetETag(eTag);
				}
				string mimeTypeFromExtension = SPUtility.GetMimeTypeFromExtension(Path.GetExtension(uri.LocalPath));
				StreamToResponse(stream, mimeTypeFromExtension, Path.GetFileName(uri.LocalPath));
				ULS.SendTraceTag(2762760u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "UserPhoto.aspx: Successfully streamed photo to client via S2S call");
				result = true;
			}
			else
			{
				ULS.SendTraceTag(4571668u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: Photo at url {0} was returned via S2S call, but did not exist.", url);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2762761u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: Photo at url {0} could not be returned via S2S call: {1}", url, ex.ToString());
			result = false;
		}
		return result;
	}

	private void StreamDefaultPictureToResponse(string requestedSize, string requestedDefault)
	{
		if (requestedDefault == null)
		{
			requestedDefault = "USER";
		}
		if (!UserProfileGlobal.UseEnhancedBrowserCachingForUserPhotos)
		{
			requestedDefault = "USER";
		}
		ULS.SendTraceTag(2757404u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "UserPhoto.aspx: Streaming default {0} picture of size {1}", requestedDefault, requestedSize);
		string text = null;
		switch (requestedDefault.ToUpperInvariant())
		{
		case "SITE":
			text = SPUtility.DefaultSiteIconFileName;
			break;
		case "SQUARESITE":
			text = requestedSize.ToUpperInvariant() switch
			{
				"S" => SPUtility.SquareSiteIconFileNameSmall, 
				"M" => SPUtility.SquareSiteIconFileNameMedium, 
				_ => SPUtility.SquareSiteIconFileNameLarge, 
			};
			break;
		case "NONE":
			base.Response.StatusCode = 404;
			base.Response.Flush();
			return;
		default:
			if (requestedSize == null)
			{
				requestedSize = "M";
			}
			text = requestedSize.ToUpperInvariant() switch
			{
				"L" => UserProfileGlobal.PROFILEIMAGE_DEFAULT_LARGE, 
				_ => UserProfileGlobal.PROFILEIMAGE_DEFAULT_MEDIUM, 
			};
			break;
		}
		string fileName = Path.Combine(PictureHttpModule.ImagesFolderPath, text);
		FileInfo fileInfo = new FileInfo(fileName);
		using FileStream stream = fileInfo.OpenRead();
		string mimeTypeFromExtension = SPUtility.GetMimeTypeFromExtension(Path.GetExtension(text));
		StreamToResponse(stream, mimeTypeFromExtension, text);
	}

	private void StreamFileToResponse(SPFile file, string contentType)
	{
		if (contentType == null || !contentType.StartsWith("image/", StringComparison.OrdinalIgnoreCase))
		{
			throw new UnauthorizedAccessException();
		}
		Stream stream = null;
		string text = base.Request.Headers["If-None-Match"];
		string etagNew = string.Empty;
		try
		{
			stream = file.OpenBinaryStream(SPOpenBinaryOptions.None, text, out etagNew);
		}
		catch (SPException)
		{
			etagNew = text;
		}
		finally
		{
			if (!string.IsNullOrEmpty(etagNew))
			{
				base.Response.Cache.SetETag(etagNew);
			}
			StreamToResponse(stream, contentType, file.Name);
			if (stream != null)
			{
				stream.Dispose();
				stream = null;
			}
		}
	}

	internal void StreamToResponse(Stream stream, string contentType, string filename)
	{
		base.Response.Clear();
		base.Response.BufferOutput = false;
		base.Response.Cache.SetCacheability(HttpCacheability.ServerAndPrivate);
		if (UserProfileGlobal.UseEnhancedBrowserCachingForUserPhotos)
		{
			int requestedCacheSeconds = GetRequestedCacheSeconds();
			base.Response.Cache.SetMaxAge(TimeSpan.FromSeconds(requestedCacheSeconds));
		}
		else
		{
			base.Response.Cache.SetMaxAge(TimeSpan.FromDays(1.0));
		}
		base.Response.ContentType = contentType;
		base.Response.AppendHeader("Content-Type", contentType);
		base.Response.AppendHeader("Content-Disposition", "attachment; filename=" + filename);
		if (stream != null)
		{
			int num = checked((int)stream.Length);
			base.Response.AppendHeader("Content-Length", num.ToString(CultureInfo.InvariantCulture));
			stream.CopyTo(base.Response.OutputStream);
			base.Response.Flush();
		}
		else
		{
			base.Response.AppendHeader("Content-Length", "0");
			base.Response.StatusCode = 304;
			HttpContext.Current.ApplicationInstance.CompleteRequest();
		}
	}

	private int GetRequestedCacheSeconds()
	{
		int num = 86400;
		if (isOwnPicture)
		{
			return num;
		}
		string value = HttpUtility.UrlDecode(base.Request.QueryString["Cache"]);
		string value2 = HttpUtility.UrlDecode(base.Request.QueryString["t"]);
		if (!string.IsNullOrEmpty(value2))
		{
			num = 31536000;
		}
		int num2 = num;
		if (!string.IsNullOrEmpty(value))
		{
			try
			{
				num2 = Convert.ToInt32(value, CultureInfo.InvariantCulture);
				if (num2 < 0)
				{
					ULS.SendTraceTag(2757405u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: Requested max-age of less than zero: {0}.  Setting to default max-age.", num2);
					num2 = num;
				}
			}
			catch (OverflowException ex)
			{
				ULS.SendTraceTag(2757406u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: Set max-age to default as an overflow exception occurred when interpreting the requested cache-time: {0}", ex.ToString());
				num2 = num;
			}
			catch (FormatException ex2)
			{
				ULS.SendTraceTag(2757407u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: Set max-age to default as a format exception occurred when interpreting the requested cache-time: {0}", ex2.ToString());
				num2 = num;
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(2757408u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: Set max-age to default as an exception occurred when interpreting the requested cache-time: {0}", ex3.ToString());
				num2 = num;
			}
		}
		return num2;
	}

	private static UserProfile TryGetProfileByAccountNameOrEmail(string accountNameOrEmail, out string accountName, out string pictureUrl, out string userGuid)
	{
		accountName = string.Empty;
		pictureUrl = string.Empty;
		userGuid = string.Empty;
		if (string.IsNullOrEmpty(accountNameOrEmail))
		{
			return null;
		}
		UserProfile userProfile = null;
		try
		{
			UserProfileManager userProfileManager = ProfileLoader.GetProfileLoader().GetUserProfileManager();
			if (userProfileManager != null)
			{
				try
				{
					userProfile = userProfileManager.GetUserProfile(accountNameOrEmail);
				}
				catch (UserNotFoundException)
				{
					try
					{
						userProfile = userProfileManager.GetUserProfileByEmail(accountNameOrEmail);
					}
					catch (UserNotFoundException)
					{
						ULS.SendTraceTag(2208652u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: Could not find user profile for account name {0}", accountNameOrEmail);
					}
				}
			}
			if (userProfile != null)
			{
				accountName = userProfile["AccountName"].Value as string;
				pictureUrl = userProfile["PictureURL"].Value as string;
				userGuid = ((Guid)userProfile["UserProfile_GUID"].Value).ToString("D", CultureInfo.InvariantCulture);
			}
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(2487246u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "UserPhoto.aspx: Could not access user profile for account name {0}: {1}", accountNameOrEmail, ex3.ToString());
			userProfile = null;
			accountName = string.Empty;
			pictureUrl = string.Empty;
			userGuid = string.Empty;
		}
		return userProfile;
	}
}
