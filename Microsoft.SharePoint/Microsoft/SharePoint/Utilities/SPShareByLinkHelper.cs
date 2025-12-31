using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal static class SPShareByLinkHelper
{
	internal enum SharingType
	{
		Default,
		Forms,
		Organization,
		Max
	}

	internal const string DummyGuestUserMembershipProvider = "g";

	internal const string GuestAccessPage = "guestaccess.aspx";

	internal const string DownloadPage = "download.aspx";

	internal const string GuestAccessTokenParam = "guestaccesstoken";

	internal const string GuestAccessTokenParamQ = "?guestaccesstoken=";

	internal const string GuestAccessTokenParamAmp = "&guestaccesstoken=";

	internal const string DocIdParam = "docid";

	internal const string FolderIdParam = "folderid";

	internal const string ForceDownloadParam = "download";

	internal const string ExpirationTimeParam = "expiration";

	internal const string UserIdParam = "userid";

	internal const string IsPreAuthUrlParam = "authurl";

	internal const string DoForceDownloadString = "1";

	internal const string ReadOnlyString = "0";

	internal const string ReadWriteString = "1";

	private const string GuestUserLoginNamePrefix = "SHAREPOINT\\";

	private const string GuestReaderLoginNameSuffix = "reader_";

	private const string GuestWriterLoginNameSuffix = "writer_";

	private static Guid SharingLinkHashType = new Guid("74AB5AED-E0FE-49E6-8226-71F69FCAB257");

	internal static string GetGuestUserDisplayName(SPWeb web, bool isReadWrite)
	{
		if (isReadWrite)
		{
			return SPResource.GetString(web.LanguageCulture, "ShareByLinkGuestContributor");
		}
		return SPResource.GetString(web.LanguageCulture, "ShareByLinkGuestReader");
	}

	internal static string GetGuestUserLogin(bool isReadWrite, Guid uniqueId, SharingType type)
	{
		StringBuilder stringBuilder = new StringBuilder("SHAREPOINT\\");
		stringBuilder.Append(isReadWrite ? "writer_" : "reader_");
		if (type != SharingType.Default)
		{
			int num = (int)type;
			stringBuilder.Append(num.ToString(CultureInfo.InvariantCulture));
			stringBuilder.Append("_");
		}
		stringBuilder.Append(uniqueId.ToString("N"));
		return stringBuilder.ToString();
	}

	internal static string GetRawGuestUserKey(string loginName)
	{
		StringBuilder stringBuilder = new StringBuilder(loginName);
		stringBuilder.Append("_");
		stringBuilder.Append(Guid.NewGuid().ToString("N"));
		return stringBuilder.ToString();
	}

	internal static string SanitizeGuestAccessQueryString(string strQuery)
	{
		if (!string.IsNullOrEmpty(strQuery))
		{
			int num = strQuery.IndexOf("?guestaccesstoken=", StringComparison.OrdinalIgnoreCase);
			if (num == -1)
			{
				num = strQuery.IndexOf("&guestaccesstoken=", StringComparison.OrdinalIgnoreCase);
			}
			if (num != -1)
			{
				int num2 = strQuery.IndexOf("&", num + 1, StringComparison.OrdinalIgnoreCase);
				strQuery = ((num2 == -1) ? strQuery.Substring(0, num + "?guestaccesstoken=".Length) : (strQuery.Substring(0, num + "?guestaccesstoken=".Length) + strQuery.Substring(num2)));
			}
		}
		return strQuery;
	}

	internal static SPUser GetGuestUser(SPWeb web, bool isReadWrite, Guid uniqueId, SharingType type)
	{
		if (web == null)
		{
			throw SPUtility.GetStandardArgumentNullException("web");
		}
		string guestUserLogin = GetGuestUserLogin(isReadWrite, uniqueId, type);
		return web.SiteUsers.GetByLoginNoThrow(guestUserLogin);
	}

	internal static SPUser GetGuestUserFromRoleAssignments(bool isReadWrite, ISPShareableByLinkObject shareableObject, SharingType type, SPRoleAssignmentCollection roleAssignments, out SPBasePermissions permissions)
	{
		SPUser result = null;
		permissions = SPBasePermissions.EmptyMask;
		string guestUserLogin = GetGuestUserLogin(isReadWrite, shareableObject.UniqueId, type);
		if (roleAssignments == null)
		{
			roleAssignments = shareableObject.Item.RoleAssignments;
		}
		foreach (SPRoleAssignment roleAssignment in roleAssignments)
		{
			SPPrincipal member = roleAssignment.Member;
			if (member.PrincipalType == SPPrincipalType.User && member is SPUser { IsShareByLinkGuestUser: not false } sPUser && guestUserLogin.Equals(sPUser.LoginName, StringComparison.OrdinalIgnoreCase))
			{
				result = sPUser;
				permissions = SPSharingPermissionsHelper.GetCombinedPermissionsFromRoleBindings(roleAssignment.RoleDefinitionBindings);
				break;
			}
		}
		return result;
	}

	internal static SharingType GetLinkType(SPUser user)
	{
		string loginName = user.LoginName;
		int num = loginName.IndexOf('_');
		int num2 = -1;
		if (num == -1)
		{
			ULS.SendTraceTag(1914624u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHelper.GetLinkType : Unable to parse LoginName");
			return SharingType.Default;
		}
		if (num != -1 && loginName.Length > num + 1)
		{
			num2 = loginName.IndexOf('_', num + 1);
		}
		if (num2 == -1 || num + 1 >= num2)
		{
			return SharingType.Default;
		}
		int num3;
		try
		{
			num3 = int.Parse(loginName.Substring(num + 1, num2 - num - 1), CultureInfo.InvariantCulture);
		}
		catch (FormatException ex)
		{
			ULS.SendTraceTag(1914625u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkHelper.GetLinkType : Unable to parse a valid type in LoginName. Exception: {0}", ex);
			return SharingType.Default;
		}
		if (num3 < 0 || num3 >= 3)
		{
			return SharingType.Default;
		}
		return (SharingType)num3;
	}

	internal static ISPShareableByLinkObject GetISPShareableByLinkObject(SPListItem item)
	{
		ISPShareableByLinkObject iSPShareableByLinkObject = item.File;
		if (iSPShareableByLinkObject == null)
		{
			iSPShareableByLinkObject = item.Folder;
		}
		return iSPShareableByLinkObject;
	}

	internal static string FormSharingLink(SPWeb web, bool isReadWrite, bool isFolder, Guid uniqueId, int userId, DateTime? expiration, SharingType type)
	{
		if (web == null)
		{
			throw SPUtility.GetStandardArgumentNullException("web");
		}
		StringBuilder stringBuilder = new StringBuilder(SPUtility.DetermineLayoutsUrl(web, HttpContext.Current, includeLCID: false, doNotInitWeb: true));
		stringBuilder.Append("guestaccess.aspx");
		stringBuilder.Append(FormQueryString(web, isReadWrite, isFolder, uniqueId, userId, expiration, type));
		return stringBuilder.ToString();
	}

	internal static string FormPreAuthUrl(SPWeb web, bool isReadWrite, bool isFolder, Guid uniqueId, int userId, DateTime expiration, SharingType type)
	{
		if (web == null)
		{
			throw SPUtility.GetStandardArgumentNullException("web");
		}
		StringBuilder stringBuilder = new StringBuilder(SPUtility.DetermineLayoutsUrl(web, HttpContext.Current, includeLCID: false, doNotInitWeb: true));
		stringBuilder.Append("download.aspx");
		stringBuilder.Append(FormQueryString(web, isReadWrite, isFolder, uniqueId, userId, expiration, type, appendToQueryString: false, null, isPreAuthUrl: true));
		return stringBuilder.ToString();
	}

	internal static Uri FormDownloadLink(SPWeb web, bool isReadWrite, bool isFolder, Guid uniqueId, int userId, DateTime expiration, SharingType type)
	{
		if (web == null)
		{
			throw SPUtility.GetStandardArgumentNullException("web");
		}
		StringBuilder stringBuilder = new StringBuilder(SPUtility.DetermineLayoutsUrl(web, HttpContext.Current, includeLCID: false, doNotInitWeb: true));
		stringBuilder.Append("download.aspx");
		stringBuilder.Append(FormQueryString(web, isReadWrite, isFolder, uniqueId, userId, expiration, type));
		return new Uri(stringBuilder.ToString());
	}

	internal static Uri FormWOPILink(SPWeb web, bool isFolder, Guid uniqueId, SPWOPIAction wopiAction, SharingType type)
	{
		return FormWOPILink(web, isFolder, uniqueId, DateTime.MaxValue, wopiAction, type);
	}

	internal static Uri FormWOPILink(SPWeb web, bool isFolder, Guid uniqueId, DateTime expiration, SPWOPIAction wopiAction, SharingType type)
	{
		if (web == null)
		{
			throw SPUtility.GetStandardArgumentNullException("web");
		}
		SPUser currentUser = web.CurrentUser;
		if (currentUser == null || !currentUser.IsShareByLinkGuestUser)
		{
			return null;
		}
		string guestUserLogin = GetGuestUserLogin(isReadWrite: true, uniqueId, type);
		bool isReadWrite = currentUser.LoginName.Equals(guestUserLogin);
		return FormWOPILink(web, isReadWrite, isFolder, uniqueId, currentUser.ID, expiration, wopiAction, type, null);
	}

	internal static Uri FormWOPILink(SPWeb web, bool isReadWrite, bool isFolder, Guid uniqueId, int userId, DateTime expiration, SPWOPIAction wopiAction, SharingType type, NameValueCollection wacDataList)
	{
		if (web == null)
		{
			throw SPUtility.GetStandardArgumentNullException("web");
		}
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(SPUtility.DetermineLayoutsUrl(web, HttpContext.Current, includeLCID: false, doNotInitWeb: true));
		stringBuilder.Append("WopiFrame.aspx");
		stringBuilder.Append(FormQueryString(web, isReadWrite, isFolder, uniqueId, userId, expiration, type, appendToQueryString: false, wacDataList));
		return new Uri(SPWOPIHost.AppendWOPIActionToUrl(stringBuilder.ToString(), wopiAction));
	}

	private static string FormQueryString(SPWeb web, bool isReadWrite, bool isFolder, Guid uniqueId, int userId, DateTime? expiration, SharingType type, bool appendToQueryString = false, NameValueCollection wacDataList = null, bool isPreAuthUrl = false)
	{
		string text;
		switch (type)
		{
		default:
			throw new NotSupportedException();
		case SharingType.Forms:
		case SharingType.Organization:
		{
			int num = (int)type;
			text = num.ToString(CultureInfo.InvariantCulture) + "_";
			break;
		}
		case SharingType.Default:
			text = string.Empty;
			break;
		}
		DateTime expiration2 = expiration ?? DateTime.MaxValue;
		text = text + (isReadWrite ? "1" : "0") + uniqueId.ToString("N");
		if (type == SharingType.Organization)
		{
			userId = 0;
		}
		string arg = GenerateGuestAccessToken(web, text, userId, expiration2, isPreAuthUrl);
		StringBuilder stringBuilder = new StringBuilder();
		if (appendToQueryString)
		{
			stringBuilder.Append("&");
		}
		else
		{
			stringBuilder.Append("?");
		}
		stringBuilder.AppendFormat("{0}={1}", "guestaccesstoken", arg);
		stringBuilder.AppendFormat("&{0}={1}", isFolder ? "folderid" : "docid", text);
		if (expiration < DateTime.MaxValue)
		{
			stringBuilder.AppendFormat("&{0}={1}", "expiration", HttpUtility.UrlEncode(expiration.ToString()));
		}
		if (isPreAuthUrl)
		{
			stringBuilder.AppendFormat("&{0}={1}", "userid", userId);
			stringBuilder.AppendFormat("&{0}={1}", "authurl", true);
		}
		if (wacDataList != null)
		{
			foreach (string key in wacDataList.Keys)
			{
				stringBuilder.AppendFormat("&{0}={1}", SPHttpUtility.UrlKeyValueEncode(key), SPHttpUtility.UrlKeyValueEncode(wacDataList[key]));
			}
		}
		return stringBuilder.ToString();
	}

	internal static List<SharingLinkInfo> GetCurrentSharingLinks(SPWeb objWeb, Guid objUniqueId, bool isReadWrite, SharingType type)
	{
		List<SharingLinkInfo> links = null;
		if (objWeb == null || Guid.Empty == objUniqueId)
		{
			ULS.SendTraceTag(8201801u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPShareByLinkHelper::GetCurrentSharingLinks - [Organization-Shareable-Links] One or more arguments are null: objWeb, objUniqueId");
			return null;
		}
		SPSharingLinksList.GetSharingLinksList(objWeb, createIfAbsent: false, delegate(SPSharingLinksList sharingLinksList)
		{
			try
			{
				if (sharingLinksList != null && sharingLinksList.TryGetSharingLinksItem(objUniqueId, out var linkItem))
				{
					links = sharingLinksList.GetAvailableSharingLinks(linkItem, SPSharingLinksList.DetermineLinkKind(type, isReadWrite));
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(8201802u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPShareByLinkHandler.GetCurrentSharingLinks : Failed to retrieve sharing links list for object ID: {0}, link: {1}, {2}", objUniqueId, isReadWrite ? "edit" : "view", ex);
			}
		});
		return links;
	}

	internal static SharingLinkInfo FindValidSharingLink(List<SharingLinkInfo> linkInfos, SharingType type, bool isReadWrite)
	{
		if (linkInfos != null)
		{
			using List<SharingLinkInfo>.Enumerator enumerator = linkInfos.GetEnumerator();
			if (enumerator.MoveNext())
			{
				SharingLinkInfo current = enumerator.Current;
				if (current.IsActive)
				{
					return current;
				}
				return null;
			}
		}
		if (type == SharingType.Organization)
		{
			SharingLinkKind linkKind = SPSharingLinksList.DetermineLinkKind(SharingType.Organization, isReadWrite);
			return new SharingLinkInfo(linkKind);
		}
		return null;
	}

	internal static string GenerateGuestAccessToken(SPWeb web, string uniqueIDString, int userId, DateTime expiration, bool isPreAuthUrl)
	{
		if (web == null)
		{
			throw SPUtility.GetStandardArgumentNullException("web");
		}
		byte[] hashData = GetHashData(uniqueIDString, userId, isPreAuthUrl);
		string str = web.GenerateHash(hashData, SharingLinkHashType, expiration);
		return HttpUtility.UrlEncode(str);
	}

	internal static bool ValidateGuestAccessToken(SPWeb web, string guestAccessToken, string uniqueIDString, int userId, DateTime expiration, bool isPreAuthUrl)
	{
		if (web == null)
		{
			throw SPUtility.GetStandardArgumentNullException("web");
		}
		byte[] hashData = GetHashData(uniqueIDString, userId, isPreAuthUrl);
		return web.ValidateHash(guestAccessToken, hashData, SharingLinkHashType, expiration);
	}

	private static byte[] GetHashData(string uniqueIDString, int userId, bool isPreAuthUrl)
	{
		if (string.IsNullOrEmpty(uniqueIDString))
		{
			throw SPUtility.GetStandardArgumentNullException("uniqueIDString");
		}
		if (userId < 0)
		{
			throw SPUtility.GetStandardArgumentException("userId");
		}
		UTF8Encoding uTF8Encoding = new UTF8Encoding();
		byte[] bytes = uTF8Encoding.GetBytes(uniqueIDString);
		int num = 4 + bytes.Length;
		if (isPreAuthUrl)
		{
			num++;
		}
		byte[] array = new byte[num];
		int num2 = 0;
		Array.Copy(BitConverter.GetBytes(userId), 0, array, num2, 4);
		num2 += 4;
		Array.Copy(bytes, 0, array, num2, bytes.Length);
		num2 += bytes.Length;
		if (isPreAuthUrl)
		{
			Array.Copy(BitConverter.GetBytes(value: true), 0, array, num2, 1);
		}
		return array;
	}
}
