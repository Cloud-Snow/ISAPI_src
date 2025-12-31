using System;
using System.Collections;
using System.DirectoryServices;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Security.Principal;
using System.Text;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration.Claims;

namespace Microsoft.Office.Server.UserProfiles;

internal class Helpers
{
	internal delegate void CodeToRun(SPWeb web);

	internal delegate void CodeToRunWithCorrelation();

	internal static void RunWithAllowUnsafeUpdates(SPWeb web, CodeToRun secureCode)
	{
		if (web == null || secureCode == null)
		{
			return;
		}
		bool allowUnsafeUpdates = web.AllowUnsafeUpdates;
		try
		{
			web.AllowUnsafeUpdates = true;
			secureCode(web);
		}
		catch
		{
			throw;
		}
		finally
		{
			web.AllowUnsafeUpdates = allowUnsafeUpdates;
		}
	}

	internal static void RunWithUserProfileIdAsCorrelation(Guid userProfileId, CodeToRunWithCorrelation delegateToRunWithCorrelation)
	{
		Guid guid = ULS.CorrelationGetVisibleID();
		Guid guid2 = Guid.Empty;
		bool flag = false;
		try
		{
			if (userProfileId == Guid.Empty)
			{
				ULS.SendTraceTag(3981511u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "User profile Id was empty. Running the delegate without profile id as correlation");
			}
			else if (guid == userProfileId)
			{
				ULS.SendTraceTag(3981512u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "User profile Id is already set as the current correlation id. Skipping initialization");
			}
			else if (guid != userProfileId)
			{
				ULS.SendTraceTag(6158102u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Setting the user profile id({0}) as the new correlation Id. Current visible correlation id is {1}. ", userProfileId, guid);
				guid2 = guid;
				ULS.CorrelationCloseExistingAndStartNew(userProfileId);
				flag = true;
				ULS.SendTraceTag(3981513u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Set the user profile id({0}) as the correlation. Current visible correlation id is {1}. Previous correlation id {2}", userProfileId, ULS.CorrelationGetVisibleID(), guid2);
			}
			delegateToRunWithCorrelation();
		}
		finally
		{
			if (flag && guid2 != Guid.Empty)
			{
				guid = ULS.CorrelationGetVisibleID();
				ULS.SendTraceTag(3981514u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Verbose, "Restoring the saved correlation id {0}", guid2);
				ULS.CorrelationCloseExistingAndStartNew(guid2);
				ULS.SendTraceTag(6158103u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Verbose, "Reverted back from previous correlation id {0}.", guid);
			}
			else if (flag)
			{
				ULS.CorrelationEnd();
			}
			flag = false;
		}
	}

	public static string GetSIDHexRepresentation(byte[] SID)
	{
		if (SID == null)
		{
			return null;
		}
		StringBuilder stringBuilder = new StringBuilder("0x", 60);
		for (int i = 0; i < SID.Length; i = checked(i + 1))
		{
			if (SID[i] < 16)
			{
				stringBuilder.Append('0');
			}
			stringBuilder.Append(SID[i].ToString("X", NumberFormatInfo.InvariantInfo));
		}
		return stringBuilder.ToString();
	}

	public static byte[] GetSIDFromHexRepresentation(string strSIDHex)
	{
		if (strSIDHex == null)
		{
			return null;
		}
		if (strSIDHex.Length < 32 || !strSIDHex.Substring(0, 2).Equals("0x") || strSIDHex.Length % 2 != 0)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs0"));
		}
		int num = checked(strSIDHex.Length - 2) / 2;
		byte[] array = new byte[num];
		checked
		{
			for (int i = 0; i < num; i++)
			{
				array[i] = byte.Parse(strSIDHex.Substring((i + 1) * 2, 2), NumberStyles.HexNumber, CultureInfo.CurrentCulture);
			}
			return array;
		}
	}

	public static bool SIDEquals(byte[] sid1, byte[] sid2)
	{
		if (sid1 == null)
		{
			return null == sid2;
		}
		if (sid2 == null)
		{
			return false;
		}
		if (sid1.Length != sid2.Length)
		{
			return false;
		}
		for (int i = 0; i < sid1.Length; i = checked(i + 1))
		{
			if (sid1[i] != sid2[i])
			{
				return false;
			}
		}
		return true;
	}

	public static string GetLDAPOctetString(byte[] rgbyBin, bool fWithByteSeperator)
	{
		char value = '\\';
		if (rgbyBin == null)
		{
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder(86);
		for (int i = 0; i < rgbyBin.Length; i = checked(i + 1))
		{
			if (fWithByteSeperator)
			{
				stringBuilder.Append(value);
			}
			if (rgbyBin[i] < 16)
			{
				stringBuilder.Append('0');
			}
			stringBuilder.Append(rgbyBin[i].ToString("X", CultureInfo.InvariantCulture));
		}
		return stringBuilder.ToString();
	}

	public static string ConvertSidToString(byte[] bSID, bool isWindowsAccount)
	{
		if (isWindowsAccount)
		{
			try
			{
				SecurityIdentifier securityIdentifier = new SecurityIdentifier(bSID, 0);
				return securityIdentifier.ToString();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1936417651u, ULSCat.msoulscat_SPS_People, ULSTraceLevel.Medium, "Error converting Sid to String format: " + ex.ToString());
				throw new UserSidException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs1"), ex);
			}
		}
		return Encoding.UTF8.GetString(bSID);
	}

	public static byte[] ConvertStringToSid(string strSID)
	{
		try
		{
			SecurityIdentifier securityIdentifier = new SecurityIdentifier(strSID);
			byte[] array = new byte[securityIdentifier.BinaryLength];
			securityIdentifier.GetBinaryForm(array, 0);
			return array;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1936417652u, ULSCat.msoulscat_SPS_People, ULSTraceLevel.Medium, "Error converting String to Sid binary format: " + ex.ToString());
			throw new UserSidException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs2"));
		}
	}

	internal static byte[] GetUpaSidForWssUser(SPUser user)
	{
		if (UserProfile.IsWindowsAccountName(user.LoginName))
		{
			return user.RawSid;
		}
		SPClaim claim = SPClaimProviderManager.Local.DecodeClaim(user.LoginName);
		if (SPActiveDirectoryClaimProvider.IsUserClaim(claim))
		{
			byte[] binaryId = user.GetBinaryId();
			SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(Encoding.UTF8.GetString(binaryId));
			if (SPClaimUserKeyUtility.IsUserKeyClaim(sPClaim) && SPOriginalIssuers.IsIssuerType(SPOriginalIssuerType.Windows, sPClaim.OriginalIssuer))
			{
				return ConvertStringToSid(sPClaim.Value);
			}
			throw new UserSidException("SPUser is claims windows user, but its user key is not.");
		}
		if (SPClaimUserUtility.IsIdentityClaim(claim))
		{
			return user.GetBinaryId();
		}
		throw new UserNameFormatException("SPUser is not a user");
	}

	internal static bool IsSidInSidHistory(string strAccountName, byte[] bOldSid)
	{
		if (bOldSid == null || strAccountName == null)
		{
			return false;
		}
		return IsSidInSidHistory(GetSidHistory(strAccountName), bOldSid);
	}

	internal static bool IsSidInSidHistory(ArrayList bSidHistoryArray, byte[] bOldSid)
	{
		if (bOldSid == null || bSidHistoryArray == null)
		{
			return false;
		}
		foreach (byte[] item in bSidHistoryArray)
		{
			if (SIDEquals(item, bOldSid))
			{
				return true;
			}
		}
		return false;
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	internal static ArrayList GetSidHistory(string strAccountName)
	{
		ArrayList arrayList = new ArrayList();
		SplitAccountNameIntoDomainAndUsername(strAccountName, out var strDomain, out var _);
		string lDAPURL = Microsoft.Office.Server.UserProfiles.DS.GetLDAPURL(strDomain, 389, WindowsSecurity.TranslateUserName(strAccountName, DS_NAME_FORMAT.DS_NT4_ACCOUNT_NAME, DS_NAME_FORMAT.DS_FQDN_1779_NAME));
		using DirectoryEntry directoryEntry = new DirectoryEntry(lDAPURL);
		PropertyValueCollection propertyValueCollection = directoryEntry.Properties["sidHistory"];
		foreach (byte[] item in propertyValueCollection)
		{
			arrayList.Add(item);
		}
		return arrayList;
	}

	internal static void SplitAccountNameIntoDomainAndUsername(string strAccountName, out string strDomain, out string strUserName)
	{
		string[] array = strAccountName.Split('\\');
		if (array.Length != 2)
		{
			throw new UserNameFormatException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfileGlobal_cs4"), new object[1] { strAccountName }));
		}
		strDomain = array[0];
		strUserName = array[1];
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	internal static bool IsGroup(string strGroupName)
	{
		string distinguishedName;
		return IsGroup(strGroupName, out distinguishedName);
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	internal static bool IsGroup(string strGroupName, out string distinguishedName)
	{
		distinguishedName = string.Empty;
		if (string.IsNullOrEmpty(strGroupName))
		{
			return false;
		}
		bool flag = false;
		bool flag2 = false;
		string[] array = strGroupName.Split('\\');
		if (1 == array.Length)
		{
			if (strGroupName.IndexOf('@') > 0)
			{
				flag = true;
			}
		}
		else if (2 == array.Length)
		{
			flag2 = true;
		}
		if (!flag && !flag2)
		{
			return false;
		}
		try
		{
			distinguishedName = WindowsSecurity.TranslateUserName(strGroupName, flag2 ? DS_NAME_FORMAT.DS_NT4_ACCOUNT_NAME : DS_NAME_FORMAT.DS_USER_PRINCIPAL_NAME, DS_NAME_FORMAT.DS_FQDN_1779_NAME);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869052261u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Error calling TranslateUserName for '{0}': {1}.", strGroupName, ex);
			return false;
		}
		if (distinguishedName != null && 0 < distinguishedName.Length)
		{
			string lDAPURL = Microsoft.Office.Server.UserProfiles.DS.GetLDAPURL(null, 389, distinguishedName);
			DirectoryEntry directoryEntry = null;
			string schemaClassName;
			try
			{
				directoryEntry = new DirectoryEntry(lDAPURL);
				schemaClassName = directoryEntry.SchemaClassName;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1869052262u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Error calling DirectoryEntry.SchemaClassName for '{0}': {1}.", lDAPURL, ex2);
				return false;
			}
			finally
			{
				directoryEntry?.Dispose();
			}
			if (StringSupport.StringCompareInvariantCulture(schemaClassName, "group", ignoreCase: true) == 0)
			{
				return true;
			}
			return false;
		}
		return false;
	}

	internal static string SerializeHashTableToXml(Hashtable htData)
	{
		if (htData == null)
		{
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder();
		XmlWriterSettings xmlWriterSettings = new XmlWriterSettings();
		xmlWriterSettings.OmitXmlDeclaration = true;
		using XmlWriter xmlWriter = XmlWriter.Create(stringBuilder, xmlWriterSettings);
		xmlWriter.WriteStartDocument();
		xmlWriter.WriteStartElement("root");
		foreach (DictionaryEntry htDatum in htData)
		{
			xmlWriter.WriteStartElement("item");
			xmlWriter.WriteAttributeString("ID", htDatum.Key.ToString());
			xmlWriter.WriteAttributeString("Value", htDatum.Value.ToString());
			xmlWriter.WriteEndElement();
		}
		xmlWriter.WriteEndElement();
		xmlWriter.WriteEndDocument();
		xmlWriter.Flush();
		return stringBuilder.ToString();
	}

	internal static XmlDocument LoadXmlDocument(string xml)
	{
		XmlDocument xmlDocument = new XmlDocument();
		TextReader textReader = null;
		try
		{
			textReader = new StringReader(xml);
			using XmlTextReader xmlTextReader = new XmlTextReader(textReader);
			textReader = null;
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
			return xmlDocument;
		}
		finally
		{
			textReader?.Dispose();
		}
	}
}
