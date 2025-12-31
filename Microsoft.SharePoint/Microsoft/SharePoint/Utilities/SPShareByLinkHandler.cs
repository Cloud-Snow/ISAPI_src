using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Web;
using Microsoft.Office.OpenWebApplication;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Utilities;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class SPShareByLinkHandler : IDisposable
{
	private bool m_shareByLinkRequest;

	private bool m_isValidated;

	private bool m_isReadWrite;

	private bool m_isFolder;

	private bool m_isWopiSupported;

	private bool m_forceDownload;

	private SPShareByLinkHelper.SharingType m_type;

	private SPWOPIAction m_wopiAction;

	private HttpContext m_context;

	private Uri m_url;

	private NameValueCollection m_parsedQueryString;

	private SPWeb m_contextWeb;

	private string m_guestAccessToken;

	private string m_uniqueIdString;

	private DateTime m_expirationTime;

	private Uri m_redirectLink;

	private Guid m_uniqueId;

	private object m_documentObject;

	private string m_userId;

	private bool m_IsPreAuthUrl;

	private SPUser m_guestUser;

	private SPSite m_guestUserSite;

	private SPWeb m_guestUserTargetWeb;

	internal bool IsShareByLinkRequest => m_shareByLinkRequest;

	internal SPWeb WebAsUser
	{
		get
		{
			if (!m_isValidated || m_guestUserTargetWeb == null)
			{
				throw new InvalidOperationException();
			}
			return m_guestUserTargetWeb;
		}
	}

	internal bool IsReadWriteRequest => m_isReadWrite;

	internal bool IsPreAuthUrl => m_IsPreAuthUrl;

	internal bool IsWOPISupported
	{
		get
		{
			if (!m_isValidated)
			{
				throw new InvalidOperationException();
			}
			return m_isWopiSupported;
		}
	}

	internal bool IsDownloadSupported
	{
		get
		{
			if (!m_isValidated)
			{
				throw new InvalidOperationException();
			}
			return SharingTypeSupportsDownload(m_type);
		}
	}

	internal SPShareByLinkHelper.SharingType SharingType
	{
		get
		{
			if (!m_isValidated)
			{
				throw new InvalidOperationException();
			}
			return m_type;
		}
	}

	internal Guid UniqueId
	{
		get
		{
			if (!m_shareByLinkRequest)
			{
				throw new InvalidOperationException();
			}
			return m_uniqueId;
		}
	}

	internal SPWOPIAction WopiAction
	{
		get
		{
			if (!m_isValidated)
			{
				throw new InvalidOperationException();
			}
			return m_wopiAction;
		}
	}

	internal object FileOrFolderObject
	{
		get
		{
			if (!m_isValidated)
			{
				throw new InvalidOperationException();
			}
			return m_documentObject;
		}
	}

	internal Uri RedirectUrl
	{
		get
		{
			if (!m_isValidated)
			{
				throw new InvalidOperationException();
			}
			return m_redirectLink;
		}
	}

	internal bool IsGuestAccessUri
	{
		get
		{
			if (!m_isValidated)
			{
				throw new InvalidOperationException();
			}
			if (m_url == null)
			{
				ULS.SendTraceTag(2103132u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Unexpected, "SPShareByLinkHandler.IsGuestAccessUri : URL is null");
				return false;
			}
			if (m_url.GetLeftPart(UriPartial.Path).EndsWith("guestaccess.aspx", StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
			return false;
		}
	}

	internal string ForceDownloadUrl
	{
		get
		{
			if (!m_isValidated)
			{
				throw new InvalidOperationException();
			}
			if (m_url == null)
			{
				ULS.SendTraceTag(2103133u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Unexpected, "SPShareByLinkHandler.ForceDownloadUrl : URL is null");
				return string.Empty;
			}
			if (!IsGuestAccessUri || !IsDownloadSupported)
			{
				ULS.SendTraceTag(2103134u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.ForceDownloadUrl : Either this is not a guest access URL or the document is not supported for download");
				return string.Empty;
			}
			StringBuilder stringBuilder = new StringBuilder(m_url.ToString());
			stringBuilder.AppendFormat("&{0}={1}", "download", "1");
			return stringBuilder.ToString();
		}
	}

	internal HttpContext Context => m_context;

	internal SPShareByLinkHandler(HttpContext context)
	{
		ResetFlags();
		m_context = context;
		m_url = context.Request.Url;
		m_parsedQueryString = m_context.Request.QueryString;
		m_contextWeb = SPControl.GetContextWeb(m_context);
		Initialize();
	}

	internal SPShareByLinkHandler(Uri url, SPWeb contextWeb)
	{
		ResetFlags();
		m_context = ((SPContext.Current != null) ? SPContext.Current.HttpRequestContext : null);
		m_url = url;
		m_contextWeb = contextWeb;
		if (string.IsNullOrEmpty(url.Query))
		{
			m_parsedQueryString = new NameValueCollection();
		}
		else
		{
			m_parsedQueryString = HttpUtility.ParseQueryString(url.Query);
		}
		Initialize();
	}

	private void ResetFlags()
	{
		m_shareByLinkRequest = false;
		m_isValidated = false;
		m_isReadWrite = false;
		m_isFolder = false;
		m_isWopiSupported = false;
		m_forceDownload = false;
		m_type = SPShareByLinkHelper.SharingType.Default;
		m_guestAccessToken = null;
		m_uniqueIdString = null;
		m_redirectLink = null;
		m_uniqueId = Guid.Empty;
		m_guestUser = null;
		m_documentObject = null;
		m_expirationTime = DateTime.MaxValue;
		m_userId = null;
		m_IsPreAuthUrl = false;
		if (m_guestUserSite != null)
		{
			m_guestUserSite.Close();
			m_guestUserSite = null;
		}
		m_guestUserTargetWeb = null;
	}

	void IDisposable.Dispose()
	{
		ResetFlags();
	}

	private bool Initialize()
	{
		ResetFlags();
		string text = m_parsedQueryString["docid"];
		string text2 = m_parsedQueryString["folderid"];
		m_guestAccessToken = m_parsedQueryString["guestaccesstoken"];
		string text3 = m_parsedQueryString["download"];
		m_forceDownload = !string.IsNullOrEmpty(text3) && text3.Equals("1", StringComparison.OrdinalIgnoreCase);
		string text4 = m_parsedQueryString["expiration"];
		m_userId = m_parsedQueryString["userid"];
		string value = m_parsedQueryString["authurl"];
		if (string.IsNullOrEmpty(m_guestAccessToken))
		{
			ULS.SendTraceTag(2103135u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.Initialize : Not a ShareByLink request - missing access token");
			return false;
		}
		if (!string.IsNullOrEmpty(text))
		{
			m_uniqueIdString = text;
			m_isFolder = false;
		}
		else
		{
			if (string.IsNullOrEmpty(text2))
			{
				ULS.SendTraceTag(1360413u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.Initialize : Invalid URL format - missing unique id");
				return false;
			}
			m_uniqueIdString = text2;
			m_isFolder = true;
		}
		if (string.IsNullOrEmpty(text4))
		{
			m_expirationTime = DateTime.MaxValue;
		}
		else
		{
			m_expirationTime = DateTime.Parse(text4);
			m_expirationTime = DateTime.SpecifyKind(m_expirationTime, DateTimeKind.Utc);
		}
		if (string.IsNullOrEmpty(value))
		{
			m_IsPreAuthUrl = false;
		}
		else
		{
			try
			{
				m_IsPreAuthUrl = bool.Parse(value);
			}
			catch (FormatException ex)
			{
				ULS.SendTraceTag(6099921u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.Initialize : Unable to parse the isPreAuthUrl parameter. Exception: {0}", ex);
				return false;
			}
		}
		string text5 = m_uniqueIdString;
		int num = text5.IndexOf('_');
		if (num != -1)
		{
			try
			{
				int num2 = int.Parse(text5.Substring(0, num), CultureInfo.InvariantCulture);
				if (num2 < 0 || num2 >= 3)
				{
					throw new FormatException();
				}
				m_type = (SPShareByLinkHelper.SharingType)num2;
			}
			catch (FormatException ex2)
			{
				ULS.SendTraceTag(1914626u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.Initialize : Unable to find a valid type in unique id. Exception: {0}", ex2);
				return false;
			}
			if (text5.Length > num + 1)
			{
				text5 = text5.Substring(num + 1);
			}
		}
		else
		{
			m_type = SPShareByLinkHelper.SharingType.Default;
		}
		if (text5.Length < 33)
		{
			ULS.SendTraceTag(1360414u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.Initialize : Unexpectedly small size of unique id string");
			return false;
		}
		if (text5.StartsWith("0", StringComparison.OrdinalIgnoreCase))
		{
			m_isReadWrite = false;
		}
		else
		{
			if (!text5.StartsWith("1", StringComparison.OrdinalIgnoreCase))
			{
				ULS.SendTraceTag(1360415u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.Initialize : Unable to read the read-write bit");
				return false;
			}
			m_isReadWrite = true;
		}
		try
		{
			m_uniqueId = Guid.Parse(text5.Substring(1));
		}
		catch (FormatException ex3)
		{
			ULS.SendTraceTag(1360416u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.Initialize : Unable to find a valid guid in unique id. Exception: {0}", ex3);
			return false;
		}
		m_shareByLinkRequest = true;
		return true;
	}

	internal bool ValidateForRedirect()
	{
		if (!m_shareByLinkRequest)
		{
			ULS.SendTraceTag(2103136u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.ValidateForRedirect : Not a valid share by link request");
			return false;
		}
		if (m_contextWeb == null)
		{
			ULS.SendTraceTag(8193030u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.ValidateForRedirect : No context web");
			return false;
		}
		Guid siteId = m_contextWeb.Site.ID;
		Guid webId = m_contextWeb.ID;
		bool success = false;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using (SPSite sPSite = new SPSite(siteId))
			{
				SPWeb web = sPSite.OpenWeb(webId);
				if (!ValidateToken(web))
				{
					ULS.SendTraceTag(1360417u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.Validate : Invalid token");
					return;
				}
				if (!ValidateDocumentInternal(web))
				{
					ULS.SendTraceTag(1360418u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.Validate : Unable to validate document - document deleted, sharing disabled, permissions changed, etc");
					return;
				}
				int userId = ((m_type != SPShareByLinkHelper.SharingType.Organization) ? m_guestUser.ID : 0);
				if (m_isWopiSupported)
				{
					if (m_type == SPShareByLinkHelper.SharingType.Default)
					{
						m_wopiAction = SPWOPIHost.GetWOPIActionFromUrl(m_url);
					}
					else
					{
						m_wopiAction = DefaultWopiActionFromType(m_type);
					}
					NameValueCollection wacDataList = WopiOM.ParseWacDataList(m_context.Request.QueryString);
					m_redirectLink = SPShareByLinkHelper.FormWOPILink(web, m_isReadWrite, m_isFolder, m_uniqueId, userId, m_expirationTime, m_wopiAction, m_type, wacDataList);
				}
				else
				{
					if (m_isFolder || !SharingTypeSupportsDownload(m_type))
					{
						ULS.SendTraceTag(1360419u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.Validate : Unsupported folder, folder's progid changed, WOPI registration removed, etc");
						m_redirectLink = null;
						return;
					}
					m_redirectLink = SPShareByLinkHelper.FormDownloadLink(web, m_isReadWrite, m_isFolder, m_uniqueId, userId, m_expirationTime, m_type);
				}
			}
			m_isValidated = true;
			success = true;
		});
		return success;
	}

	internal bool ValidateForOpen()
	{
		if (!m_shareByLinkRequest)
		{
			ULS.SendTraceTag(2103137u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.ValidateForOpen : Not a valid share by link request");
			return false;
		}
		if (m_contextWeb == null)
		{
			ULS.SendTraceTag(8193031u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.ValidateForOpen : No context web");
			return false;
		}
		Guid siteId = m_contextWeb.Site.ID;
		Guid webId = m_contextWeb.ID;
		bool success = false;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using (SPSite sPSite = new SPSite(siteId))
			{
				SPWeb web = sPSite.OpenWeb(webId);
				if (!ValidateToken(web))
				{
					ULS.SendTraceTag(1360448u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.Validate : Invalid token");
					return;
				}
			}
			success = true;
		});
		if (!success)
		{
			return false;
		}
		m_guestUserSite = new SPSite(siteId, m_guestUser.UserToken);
		try
		{
			m_guestUserTargetWeb = m_guestUserSite.OpenWeb(webId);
			if (!ValidateDocumentInternal(m_guestUserTargetWeb))
			{
				ULS.SendTraceTag(1360449u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.Validate : Unable to open document as guest user - he probably doesn't have permissions");
				return false;
			}
			if (m_isFolder && !m_isWopiSupported)
			{
				ULS.SendTraceTag(1360450u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.Validate : Unsupported folder, folder's progid changed or WOPI registration removed");
				return false;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1360451u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.Validate : Unable to open document as guest user - he probably doesn't have permissions. Ex: {0}", ex);
			return false;
		}
		m_isValidated = true;
		return true;
	}

	private bool ValidateToken(SPWeb web)
	{
		if (!m_shareByLinkRequest)
		{
			throw new InvalidOperationException();
		}
		int userId = 0;
		bool flag = SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CompanyWideSharingLinks);
		if (m_type == SPShareByLinkHelper.SharingType.Organization)
		{
			if (!flag)
			{
				ULS.SendTraceTag(8450326u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.IsShareableByLink : Requested Organization link while CompanyWideSharingLinks flight is DISABLED.");
				return false;
			}
			List<SharingLinkInfo> currentSharingLinks = SPShareByLinkHelper.GetCurrentSharingLinks(web, m_uniqueId, m_isReadWrite, m_type);
			SharingLinkInfo sharingLinkInfo = SPShareByLinkHelper.FindValidSharingLink(currentSharingLinks, m_type, m_isReadWrite);
			if (sharingLinkInfo == null || sharingLinkInfo.LinkKind != SPSharingLinksList.DetermineLinkKind(m_type, m_isReadWrite))
			{
				ULS.SendTraceTag(8450327u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.IsShareableByLink : No valid {0} Organization link found", m_isReadWrite ? "edit" : "read");
				return false;
			}
		}
		else
		{
			if ((!m_IsPreAuthUrl && !web.Site.ShareByLinkEnabled) || (m_IsPreAuthUrl && string.IsNullOrEmpty(m_userId)))
			{
				ULS.SendTraceTag(1360452u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.Validate : Sharing disabled at SPSite level - SPSite.ShareByLinkEnabled is false");
				return false;
			}
			if (m_IsPreAuthUrl && !string.IsNullOrEmpty(m_userId))
			{
				m_guestUser = web.SiteUsers.GetByIDNoThrow(int.Parse(m_userId));
			}
			else
			{
				string guestUserLogin = SPShareByLinkHelper.GetGuestUserLogin(m_isReadWrite, m_uniqueId, m_type);
				m_guestUser = web.SiteUsers.GetByLoginNoThrow(guestUserLogin);
			}
			if (m_guestUser == null)
			{
				ULS.SendTraceTag(1360453u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.Validate : Guest user not found, document was probably unshared or the admin deleted the user manually");
				return false;
			}
			userId = m_guestUser.ID;
		}
		if (!SPShareByLinkHelper.ValidateGuestAccessToken(web, m_guestAccessToken, m_uniqueIdString, userId, m_expirationTime, m_IsPreAuthUrl))
		{
			ULS.SendTraceTag(1360454u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.Validate : Invalid guest access token, document was probably unshared or someone is trying invalid URLs");
			return false;
		}
		if (m_IsPreAuthUrl && !string.IsNullOrEmpty(m_userId))
		{
			ULS.SendTraceTag(6099922u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "SPShareByLinkHandler.Validate : Trying to access pre auth url with token {0}", m_guestAccessToken);
		}
		return true;
	}

	private bool ValidateDocumentInternal(SPWeb web)
	{
		if (!m_shareByLinkRequest)
		{
			throw new InvalidOperationException();
		}
		SPListItem sPListItem = null;
		if (m_isFolder)
		{
			SPFolder folder = web.GetFolder(m_uniqueId);
			sPListItem = folder.Item;
			m_documentObject = folder;
			if (!m_forceDownload && web.Site.WebApplication.UseClaimsAuthentication)
			{
				m_isWopiSupported = SPWOPIHost.IsWOPIEnabled(string.Empty, folder.ProgID, SPWOPIAction.Default, isShareByLinkRequest: true);
			}
		}
		else
		{
			SPFile file = web.GetFile(m_uniqueId);
			sPListItem = file.Item;
			m_documentObject = file;
			if (!m_forceDownload && web.Site.WebApplication.UseClaimsAuthentication)
			{
				m_isWopiSupported = SPWOPIHost.IsWOPIEnabled(Path.GetExtension(file.Name), string.Empty, SPWOPIAction.Default, isShareByLinkRequest: true);
			}
		}
		if (sPListItem == null || (m_type != SPShareByLinkHelper.SharingType.Organization && !sPListItem.DoesUserHavePermissions(m_guestUser, (SPBasePermissions)(m_isReadWrite ? 4 : 1))))
		{
			ULS.SendTraceTag(1360455u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHandler.Validate : Guest user doesn't have permissions, document was probably unshared or someone is trying invalid URLs");
			return false;
		}
		return true;
	}

	private bool SharingTypeSupportsDownload(SPShareByLinkHelper.SharingType type)
	{
		bool result = false;
		switch (type)
		{
		case SPShareByLinkHelper.SharingType.Default:
		case SPShareByLinkHelper.SharingType.Organization:
			result = true;
			break;
		}
		return result;
	}

	private SPWOPIAction DefaultWopiActionFromType(SPShareByLinkHelper.SharingType type)
	{
		if (type == SPShareByLinkHelper.SharingType.Forms)
		{
			return SPWOPIAction.FormSubmit;
		}
		return SPWOPIAction.Default;
	}
}
