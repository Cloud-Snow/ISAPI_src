using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.DirectoryServices;
using System.DirectoryServices.Protocols;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.ServiceProcess;
using System.Text;
using System.Web;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Security;
using Microsoft.Office.Server.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class DS
{
	[SecurityPermission(SecurityAction.Assert, Flags = SecurityPermissionFlag.UnmanagedCode)]
	internal class DSNativeMethods
	{
		public struct GUID
		{
			public uint Data1;

			public ushort Data2;

			public ushort Data3;

			[MarshalAs(UnmanagedType.ByValArray, SizeConst = 8)]
			public byte[] Data4;
		}

		[StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
		public struct DOMAIN_CONTROLLER_INFO
		{
			public string DomainControllerName;

			public string DomainControllerAddress;

			public uint DomainControllerAddressType;

			public GUID DomainGuid;

			public string DomainName;

			public string DnsForestName;

			public uint Flags;

			public string DcSiteName;

			public string ClientSiteName;
		}

		public const uint DS_FORCE_REDISCOVERY = 1u;

		public const uint DS_DIRECTORY_SERVICE_REQUIRED = 16u;

		public const uint DS_DIRECTORY_SERVICE_PREFERRED = 32u;

		public const uint DS_GC_SERVER_REQUIRED = 64u;

		public const uint DS_PDC_REQUIRED = 128u;

		public const uint DS_BACKGROUND_ONLY = 256u;

		public const uint DS_IP_REQUIRED = 512u;

		public const uint DS_KDC_REQUIRED = 1024u;

		public const uint DS_TIMESERV_REQUIRED = 2048u;

		public const uint DS_WRITABLE_REQUIRED = 4096u;

		public const uint DS_GOOD_TIMESERV_PREFERRED = 8192u;

		public const uint DS_AVOID_SELF = 16384u;

		public const uint DS_ONLY_LDAP_NEEDED = 32768u;

		public const uint DS_IS_FLAT_NAME = 65536u;

		public const uint DS_IS_DNS_NAME = 131072u;

		public const uint DS_RETURN_DNS_NAME = 1073741824u;

		public const uint DS_RETURN_FLAT_NAME = 2147483648u;

		public const uint DS_ONLY_DO_SITE_NAME = 1u;

		public const uint DS_NOTIFY_AFTER_SITE_RECORDS = 2u;

		public const uint ERROR_FILEMARK_DETECTED = 1101u;

		public const uint ERROR_NO_MORE_ITEMS = 259u;

		public const uint DNS_ERROR_RCODE_NAME_ERROR = 9003u;

		public const uint ERROR_DS_GC_NOT_AVAILABLE = 8217u;

		[DllImport("netapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
		public static extern int DsGetDcNameW(string ComputerName, string DomainName, IntPtr DomainGUID, string SiteName, uint Flags, out IntPtr DomainControllerInfo);

		[DllImport("netapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
		public static extern int NetApiBufferFree(IntPtr Buffer);

		[DllImport("netapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
		public static extern int DsGetDcOpen(string DnsName, uint OptionFlags, string SiteName, IntPtr DomainGuid, string DnsForestName, uint DcFlags, out IntPtr RetGetDcContext);

		[DllImport("netapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
		public static extern void DsGetDcClose(IntPtr GetDcContextHandle);

		[DllImport("netapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
		public static extern int DsGetDcNext(IntPtr GetDcContextHandle, out IntPtr SockAddressCount, out IntPtr SockAddresses, out IntPtr DnsHostName);
	}

	public const int DEFAULT_LDAP_PORT = 389;

	public const int DEFAULT_TIMEOUT = 120;

	public const int DEFAULT_PAGESIZE = 10;

	public const string SchemaDisplayName = "lDAPDisplayName";

	public static string GetLDAPURL(string server, int port, string pathDN)
	{
		string text = ((server != null && server.Trim().Length > 0) ? (server.Trim() + ((port == 389) ? "" : (":" + port.ToString(NumberFormatInfo.InvariantInfo))) + "/") : "");
		return "LDAP://" + text + EncodeDistinguishedNameForLDAPString(pathDN);
	}

	public static string EncodeDistinguishedNameForLDAPString(string strDistinguishedName)
	{
		if (strDistinguishedName == null || strDistinguishedName.Length <= 0)
		{
			return string.Empty;
		}
		return strDistinguishedName.Replace("!", "\\21").Replace("*", "\\2A").Replace("/", "\\2F")
			.Replace(":", "\\3A")
			.Replace("?", "\\3F");
	}

	public static string GetCurrentDomainName()
	{
		try
		{
			using (getRevertedSecurityContextIfUnderWebContext())
			{
				string rootDSEEntry = GetRootDSEEntry("defaultNamingContext");
				return GetFirstNamingAttribute(rootDSEEntry);
			}
		}
		catch (COMException ex)
		{
			ULS.SendTraceTag(1869046369u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "DS::GetCurrentDomainName(): {0}.", ex);
			throw new UserProfileException(StringResourceManager.GetString("Exception_Helpers_cs4"), ex);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1869046371u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "DS::GetCurrentDomainName(): {0}.", ex2);
			throw;
		}
	}

	internal static string GetFirstNamingAttribute(string DN)
	{
		string message = StringResourceManager.GetString("Exception_Helpers_cs7");
		int num = DN.IndexOf('=');
		if (num == -1)
		{
			throw new ArgumentException(message, "DN");
		}
		checked
		{
			int num2 = DN.IndexOf(',', num + 1);
			if (num2 == -1)
			{
				num2 = DN.Length;
			}
			return DN.Substring(num + 1, num2 - num - 1);
		}
	}

	internal static string GetRootDSEEntry(string entryName)
	{
		return GetServerRootDSEEntry(null, entryName);
	}

	internal static AuthenticationTypes GetDSAuth(bool isAD, bool useSSL)
	{
		AuthenticationTypes authenticationTypes = AuthenticationTypes.ReadonlyServer | AuthenticationTypes.FastBind | AuthenticationTypes.ServerBind;
		if (useSSL)
		{
			authenticationTypes |= AuthenticationTypes.Encryption;
		}
		if (isAD)
		{
			authenticationTypes |= AuthenticationTypes.Secure;
		}
		return authenticationTypes;
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	internal static string GetRootNamingContext(string server, int port)
	{
		DirectoryEntry directoryEntry = new DirectoryEntry(GetLDAPURL(server, port, "rootDSE"), null, null, GetDSAuth(isAD: false, useSSL: false));
		string result = null;
		try
		{
			System.DirectoryServices.PropertyCollection properties = directoryEntry.Properties;
			if (properties["DefaultNamingContext"].Count > 0)
			{
				result = (string)properties["DefaultNamingContext"][0];
			}
			else
			{
				foreach (string item in properties["namingContexts"])
				{
					if (!IsKnownNamingContext(item))
					{
						result = item;
						break;
					}
				}
			}
		}
		catch (COMException ex)
		{
			switch ((uint)ex.ErrorCode)
			{
			case 2147942405u:
			case 2147950640u:
				throw new Microsoft.Office.Server.UserProfiles.DSAccessDeniedException(StringResourceManager.GetString("Exception_Helpers_cs8"), ex);
			case 2147950650u:
				throw new Microsoft.Office.Server.UserProfiles.DSServerDownException(StringResourceManager.GetString("Exception_Helpers_cs9"), ex);
			default:
			{
				string text2 = string.Format(CultureInfo.InvariantCulture, "Fail to get server ({0})'s rootDSE.", new object[1] { (server != null) ? server : "<null>" });
				ULS.SendTraceTag(1869046382u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "DS::GetRootNamingContext(), error = {0}: {1}.", text2, ex);
				throw new UserProfileException(text2, ex);
			}
			}
		}
		finally
		{
			directoryEntry.Close();
			directoryEntry.Dispose();
		}
		return result;
	}

	private static bool IsKnownNamingContext(string ldapURL)
	{
		string text = ldapURL.ToUpperInvariant();
		string[] array = new string[2] { "CN=CONFIGURATION", "CN=SCHEMA," };
		string[] array2 = array;
		foreach (string value in array2)
		{
			if (text.StartsWith(value, StringComparison.Ordinal))
			{
				return true;
			}
		}
		return false;
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	internal static string GetServerRootDSEEntry(string strServer, string entryName)
	{
		string text = null;
		DirectoryEntry directoryEntry = new DirectoryEntry(GetLDAPURL(strServer, 389, "rootDSE"), null, null, GetDSAuth(isAD: false, useSSL: false));
		try
		{
			return (string)directoryEntry.Properties[entryName][0];
		}
		catch (COMException ex)
		{
			switch ((uint)ex.ErrorCode)
			{
			case 2147942405u:
			case 2147950640u:
				throw new Microsoft.Office.Server.UserProfiles.DSAccessDeniedException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Helpers_cs10"), new object[1] { entryName }), ex);
			case 2147950650u:
				throw new Microsoft.Office.Server.UserProfiles.DSServerDownException(StringResourceManager.GetString("Exception_Helpers_cs9"), ex);
			default:
			{
				string text2 = string.Format(CultureInfo.InvariantCulture, "Fail to get server ({0})'s rootDSE property: {1}.", new object[2]
				{
					(strServer != null) ? strServer : "<null>",
					(entryName != null) ? entryName : "<null>"
				});
				ULS.SendTraceTag(1869046383u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "DS::GetServerRootDSEEntry(): (error = {0}) {1}.", text2, ex);
				throw new UserProfileException(text2, ex);
			}
			}
		}
		finally
		{
			directoryEntry.Close();
			directoryEntry.Dispose();
		}
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	internal static string GetServerDNS(string serverDN)
	{
		string text = null;
		DirectoryEntry directoryEntry = new DirectoryEntry(GetLDAPURL(null, 389, serverDN));
		try
		{
			return (string)directoryEntry.Properties["dNSHostName"][0];
		}
		catch (COMException ex)
		{
			switch ((uint)ex.ErrorCode)
			{
			case 2147942405u:
			case 2147950640u:
				throw new Microsoft.Office.Server.UserProfiles.DSAccessDeniedException(StringResourceManager.GetString("Exception_Helpers_cs11"), ex);
			case 2147950650u:
				throw new Microsoft.Office.Server.UserProfiles.DSServerDownException(StringResourceManager.GetString("Exception_Helpers_cs9"), ex);
			default:
			{
				string text2 = string.Format(CultureInfo.InvariantCulture, "Fail to get server ({0})'s DNS name.", new object[1] { (serverDN != null) ? serverDN : "<null>" });
				ULS.SendTraceTag(1869046634u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "DS::GetServerDNS(): (error = {0}) {1}.", text2, ex);
				throw new UserProfileException(text2, ex);
			}
			}
		}
		finally
		{
			directoryEntry.Close();
			directoryEntry.Dispose();
		}
	}

	internal static DSNativeMethods.DOMAIN_CONTROLLER_INFO GetDomainControllerInfo(string strDomain)
	{
		IntPtr DomainControllerInfo = IntPtr.Zero;
		int num = DSNativeMethods.DsGetDcNameW(null, strDomain, IntPtr.Zero, null, 1073741840u, out DomainControllerInfo);
		if (num != 0)
		{
			ProcessDCWIn32Exception(num, Marshal.GetLastWin32Error());
		}
		DSNativeMethods.DOMAIN_CONTROLLER_INFO result = (DSNativeMethods.DOMAIN_CONTROLLER_INFO)Marshal.PtrToStructure(DomainControllerInfo, typeof(DSNativeMethods.DOMAIN_CONTROLLER_INFO));
		num = DSNativeMethods.NetApiBufferFree(DomainControllerInfo);
		if (num != 0)
		{
			ProcessDCWIn32Exception(num, Marshal.GetLastWin32Error());
		}
		return result;
	}

	private static void ProcessDCWIn32Exception(int ret, int win32err)
	{
		switch (ret)
		{
		case 1355:
			throw new Microsoft.Office.Server.UserProfiles.DSDomainNotFoundException(StringResourceManager.GetString("Exception_Helpers_cs12"), new Win32Exception(ret));
		case 1212:
			throw new Microsoft.Office.Server.UserProfiles.DSInvalidDomainNameException(StringResourceManager.GetString("Exception_Helpers_cs13"), new Win32Exception(ret));
		default:
			throw new Win32Exception(win32err);
		}
	}

	internal static string GetDCName(string strDomain)
	{
		return GetDomainControllerInfo(strDomain).DomainControllerName.Substring(2);
	}

	internal static string GetDomainDNSName(string strDomain)
	{
		return GetDomainControllerInfo(strDomain).DomainName;
	}

	internal static Array EnumerateDCs(string strDomain)
	{
		ArrayList arrayList = new ArrayList();
		string domainDNSName = GetDomainDNSName(strDomain);
		IntPtr RetGetDcContext = IntPtr.Zero;
		int num = 0;
		try
		{
			num = DSNativeMethods.DsGetDcOpen(domainDNSName, 2u, null, IntPtr.Zero, null, 0u, out RetGetDcContext);
			if (num != 0)
			{
				ProcessDCWIn32Exception(num, Marshal.GetLastWin32Error());
			}
			IntPtr DnsHostName = IntPtr.Zero;
			IntPtr SockAddressCount = IntPtr.Zero;
			string empty = string.Empty;
			num = DSNativeMethods.DsGetDcNext(RetGetDcContext, out SockAddressCount, out SockAddressCount, out DnsHostName);
			if (num != 0)
			{
				Marshal.GetLastWin32Error();
			}
			while (num == 0 || (long)num == 9003 || 1101L == num)
			{
				if (num == 0)
				{
					empty = Marshal.PtrToStringAuto(DnsHostName).Trim().ToLowerInvariant();
					num = DSNativeMethods.NetApiBufferFree(DnsHostName);
					if (num != 0)
					{
						Marshal.GetLastWin32Error();
						break;
					}
					if (!arrayList.Contains(empty))
					{
						arrayList.Add(empty);
					}
				}
				num = DSNativeMethods.DsGetDcNext(RetGetDcContext, out SockAddressCount, out SockAddressCount, out DnsHostName);
				if (num != 0)
				{
					Marshal.GetLastWin32Error();
				}
				if (1101L == num && arrayList.Count > 0)
				{
					break;
				}
			}
			if (1101L != num && 259L != num)
			{
				ProcessDCWIn32Exception(num, Marshal.GetLastWin32Error());
			}
		}
		finally
		{
			if (RetGetDcContext != IntPtr.Zero)
			{
				DSNativeMethods.DsGetDcClose(RetGetDcContext);
				Marshal.GetLastWin32Error();
			}
		}
		return arrayList.ToArray(typeof(string));
	}

	internal static Microsoft.Office.Server.Security.SecurityContext getRevertedSecurityContextIfUnderWebContext()
	{
		Microsoft.Office.Server.Security.SecurityContext result = null;
		HttpContext current = HttpContext.Current;
		if (current != null)
		{
			result = ServerApplication.BeginSecurityContext();
		}
		return result;
	}

	internal static bool getPropertyDefinition(object SchemaContainer, string propertyName, ref Microsoft.Office.Server.UserProfiles.ImportAttribute propertyDefinition)
	{
		propertyDefinition.Name = propertyName;
		object obj = null;
		try
		{
			obj = SchemaContainer.GetType().InvokeMember("GetObject", BindingFlags.InvokeMethod, null, SchemaContainer, new object[2] { "Property", propertyName }, CultureInfo.InvariantCulture);
		}
		catch
		{
			return false;
		}
		propertyDefinition.MultiValued = (bool)obj.GetType().InvokeMember("MultiValued", BindingFlags.GetProperty, null, obj, null, CultureInfo.InvariantCulture);
		return true;
	}

	internal static void GetAttributesForClassFromAbstractSchema(DirectoryEntry objAbstractSchemaDE, ref SortedList attributes, ref Hashtable ldapPropertyDefinitions)
	{
		string[] array = new string[2] { "MandatoryProperties", "OptionalProperties" };
		if (attributes == null)
		{
			throw new ArgumentNullException("attributes");
		}
		if (ldapPropertyDefinitions == null)
		{
			throw new ArgumentNullException("ldapPropertyDefinitions");
		}
		try
		{
			object nativeObject = objAbstractSchemaDE.NativeObject;
			Type type = nativeObject.GetType();
			object nativeObject2 = objAbstractSchemaDE.Parent.NativeObject;
			Microsoft.Office.Server.UserProfiles.ImportAttribute propertyDefinition = default(Microsoft.Office.Server.UserProfiles.ImportAttribute);
			string[] array2 = array;
			foreach (string name in array2)
			{
				Array array3 = (Array)type.InvokeMember(name, BindingFlags.GetProperty, null, nativeObject, null, CultureInfo.CurrentCulture);
				foreach (string item in array3)
				{
					if (attributes.Contains(item))
					{
						continue;
					}
					attributes.Add(item, item);
					if (!ldapPropertyDefinitions.ContainsKey(item))
					{
						if (getPropertyDefinition(nativeObject2, item, ref propertyDefinition))
						{
							ldapPropertyDefinitions.Add(item, propertyDefinition);
						}
						else
						{
							ULS.SendTraceTag(1869046647u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "GetAttributesForClassFromAbstractSchema enumerated an attribute that is not in schema container. It could be due to not yet refreshed schema cache managed by ADSI.");
						}
					}
				}
			}
		}
		catch (Exception ex)
		{
			string text2 = string.Format(CultureInfo.InvariantCulture, "Fail to enumerate  attributes for schema: {0}.", new object[1] { (objAbstractSchemaDE.Name != null) ? objAbstractSchemaDE.Name : "<null>" });
			ULS.SendTraceTag(1869046884u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "DS::GetAttributesForClassFromAbstractSchema(): (error = {0}) {1}.", text2, ex);
			throw new UserProfileException(text2, ex);
		}
		finally
		{
			if (objAbstractSchemaDE != null)
			{
				objAbstractSchemaDE.Close();
				objAbstractSchemaDE.Dispose();
			}
		}
	}

	internal static ResultPropertyCollection GetUserPropCollectionByAccountName(string strAccountName, UserFormat unt)
	{
		if (strAccountName == null || strAccountName.Trim().Length == 0)
		{
			return null;
		}
		ResultPropertyCollection result = null;
		try
		{
			byte[] sidFromAccount = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSidFromAccount(strAccountName);
			result = GetUserPropCollectionBySID(sidFromAccount);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869046887u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserPicker.GetUserPropCollectionByAccountName(). It could be due to Non_AD environment: {0}.", ex);
		}
		return result;
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	internal static ResultPropertyCollection GetUserPropCollectionBySID(byte[] rgbySID)
	{
		if (rgbySID == null)
		{
			return null;
		}
		ResultPropertyCollection result = null;
		try
		{
			string strFilter = string.Format(CultureInfo.InvariantCulture, "(&(objectSID={0}))", new object[1] { Microsoft.Office.Server.UserProfiles.Helpers.GetLDAPOctetString(rgbySID, fWithByteSeperator: true) });
			if (AudienceManager.SearchFromGC(strFilter, null, 120, fSortResult: false, null, out var rgResults) != 0)
			{
				throw new System.ServiceProcess.TimeoutException("Cannot find user within the allotted time limit.");
			}
			if (rgResults.Count > 0)
			{
				result = (ResultPropertyCollection)rgResults[0];
				if (rgResults.Count > 1)
				{
					StringBuilder stringBuilder = new StringBuilder(200);
					for (int i = 0; i < rgResults.Count; i = checked(i + 1))
					{
						stringBuilder.Append((string)((ResultPropertyCollection)rgResults[i])["DistinguishedName"][0] + "<>");
					}
					ULS.SendTraceTag(1869046891u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "More than one user are returned in UserPicker.GetUserPropCollectionBySID) {0}: {1}.", Microsoft.Office.Server.UserProfiles.Helpers.GetSIDHexRepresentation(rgbySID), stringBuilder.ToString());
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869046892u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserPicker.GetUserPropCollectionBySID(). It could be due to Non_AD environment: {0}.", ex);
		}
		return result;
	}

	internal static bool QueryADForFirstResult(DirectoryEntry searchRoot, string query, string[] wantedProperties, out ResultPropertyCollection entityProperties)
	{
		SearchAD(searchRoot, query, wantedProperties, TimeSpan.FromSeconds(120.0), 1, sort: false, null, out var foundEntities);
		if (foundEntities.Count == 0)
		{
			entityProperties = null;
			return false;
		}
		entityProperties = foundEntities[0];
		return true;
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	internal static bool SearchAD(DirectoryEntry searchRoot, string query, string[] wantedProperties, TimeSpan timeout, int maxResults, bool sort, string sortByPropertyName, out IList<ResultPropertyCollection> foundEntities)
	{
		using (getRevertedSecurityContextIfUnderWebContext())
		{
			using DirectorySearcher searcher = new DirectorySearcher(searchRoot);
			return QueryADSearcher(searcher, query, wantedProperties, timeout, maxResults, sort, sortByPropertyName, out foundEntities);
		}
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	private static bool QueryADSearcher(DirectorySearcher searcher, string query, string[] wantedProperties, TimeSpan timeout, int maxResults, bool sort, string sortByPropertyName, out IList<ResultPropertyCollection> foundEntities)
	{
		bool result = true;
		searcher.Filter = query;
		searcher.PageSize = 10;
		searcher.SearchScope = System.DirectoryServices.SearchScope.Subtree;
		if (wantedProperties != null)
		{
			searcher.PropertiesToLoad.AddRange(wantedProperties);
		}
		searcher.ReferralChasing = ReferralChasingOption.None;
		searcher.ServerPageTimeLimit = timeout;
		searcher.ServerTimeLimit = timeout;
		checked
		{
			try
			{
				Stopwatch stopwatch = Stopwatch.StartNew();
				int num = 0;
				using SearchResultCollection searchResultCollection = searcher.FindAll();
				if (sort)
				{
					SortedList<string, ResultPropertyCollection> sortedList = new SortedList<string, ResultPropertyCollection>(20, Comparer<string>.Default);
					foreach (SearchResult item in searchResultCollection)
					{
						ResultPropertyCollection properties = item.Properties;
						string text = GetFirstPropValue<string>(properties, sortByPropertyName) ?? string.Empty;
						text += GetFirstPropValue<string>(properties, "DistinguishedName");
						sortedList.Add(text, properties);
						if ((maxResults > 0 && ++num >= maxResults) || stopwatch.Elapsed > timeout)
						{
							result = false;
							break;
						}
					}
					foundEntities = sortedList.Values;
				}
				else
				{
					List<ResultPropertyCollection> list = new List<ResultPropertyCollection>(20);
					foreach (SearchResult item2 in searchResultCollection)
					{
						list.Add(item2.Properties);
						if ((maxResults > 0 && ++num >= maxResults) || stopwatch.Elapsed > timeout)
						{
							result = false;
							break;
						}
					}
					foundEntities = list.ToArray();
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6045912u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "DS::QueryADSearcher: Exception: {0}", ex);
				throw;
			}
			return result;
		}
	}

	internal static bool TryGetBinaryAttributeValue(SearchResultEntry adEntry, string attributeName, out byte[] value, bool ignoreEmptyValue = false)
	{
		return TryGetAttributeValueImpl<byte[]>(adEntry, attributeName, ignoreEmptyValue, null, out value);
	}

	internal static bool TryGetStringAttributeValue(SearchResultEntry adEntry, string attributeName, out string value, bool ignoreEmptyValue = false)
	{
		return TryGetAttributeValueImpl(adEntry, attributeName, ignoreEmptyValue, "", out value);
	}

	private static bool TryGetAttributeValueImpl<T>(SearchResultEntry adEntry, string attributeName, bool ignoreEmptyValue, T defaultValue, out T destValue)
	{
		if (!adEntry.Attributes.Contains(attributeName))
		{
			destValue = defaultValue;
			return false;
		}
		DirectoryAttribute directoryAttribute = adEntry.Attributes[attributeName];
		if (directoryAttribute == null)
		{
			destValue = defaultValue;
			return false;
		}
		object[] values = directoryAttribute.GetValues(typeof(T));
		destValue = defaultValue;
		if (values != null && values.Length > 0)
		{
			destValue = (T)values[0];
		}
		else if (ignoreEmptyValue)
		{
			return false;
		}
		return true;
	}

	internal static byte[] GetSID(string strAccountName, UserFormat unt)
	{
		byte[] result = null;
		ResultPropertyCollection userPropCollectionByAccountName = GetUserPropCollectionByAccountName(strAccountName, unt);
		if (userPropCollectionByAccountName != null)
		{
			result = GetSID(userPropCollectionByAccountName);
		}
		return result;
	}

	internal static string GetAccountName(byte[] rgbySID, UserFormat unt)
	{
		string text = null;
		try
		{
			text = WindowsSecurity.TranslateUserName(Microsoft.Office.Server.UserProfiles.Helpers.ConvertSidToString(rgbySID, isWindowsAccount: true), DS_NAME_FORMAT.DS_SID_OR_SID_HISTORY_NAME, (UserFormat.NTAccountName == unt) ? DS_NAME_FORMAT.DS_NT4_ACCOUNT_NAME : DS_NAME_FORMAT.DS_USER_PRINCIPAL_NAME);
		}
		catch
		{
		}
		if (text == null && UserFormat.NTAccountName == unt)
		{
			try
			{
				text = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetAccountFromSid(rgbySID);
			}
			catch
			{
			}
		}
		return text;
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	internal static byte[] GetSID(ResultPropertyCollection propcol)
	{
		if (propcol == null)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_Helpers_cs16"), "propcol");
		}
		ResultPropertyValueCollection resultPropertyValueCollection = propcol["objectSID"];
		if (resultPropertyValueCollection != null && resultPropertyValueCollection[0] != null)
		{
			return (byte[])resultPropertyValueCollection[0];
		}
		return null;
	}

	internal static string GetAccountName(ResultPropertyCollection propcol, UserFormat unt)
	{
		string text = null;
		if (UserFormat.UserPrincipalName == unt)
		{
			return GetProp(propcol, "UserPrincipalName");
		}
		return GetAccountName(GetSID(propcol), unt);
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	internal static string GetProp(ResultPropertyCollection propcol, string propName)
	{
		return GetFirstPropValue<string>(propcol, propName);
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	internal static string[] GetPropValues(ResultPropertyCollection propcol, string propName)
	{
		return GetAllPropValues<string>(propcol, propName);
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	internal static T GetFirstPropValue<T>(ResultPropertyCollection propcol, string propName)
	{
		if (propcol == null)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_Helpers_cs16"), "propcol");
		}
		ResultPropertyValueCollection resultPropertyValueCollection = propcol[propName];
		if (resultPropertyValueCollection == null || resultPropertyValueCollection.Count == 0)
		{
			return default(T);
		}
		object obj = resultPropertyValueCollection[0];
		if (!(obj is T))
		{
			return default(T);
		}
		return (T)obj;
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	internal static T[] GetAllPropValues<T>(ResultPropertyCollection propcol, string propName)
	{
		if (propcol == null)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_Helpers_cs16"), "propcol");
		}
		ResultPropertyValueCollection resultPropertyValueCollection = propcol[propName];
		if (resultPropertyValueCollection == null)
		{
			return null;
		}
		T[] array = new T[resultPropertyValueCollection.Count];
		for (int i = 0; i < resultPropertyValueCollection.Count; i = checked(i + 1))
		{
			object obj = resultPropertyValueCollection[i];
			T val = ((obj is T) ? ((T)obj) : default(T));
			array[i] = val;
		}
		return array;
	}

	internal static string ProcessPreferredName(string strPreferredName, string strAccountName)
	{
		if (strPreferredName != null && strPreferredName.Trim().Length != 0)
		{
			return strPreferredName;
		}
		return strAccountName;
	}

	internal static char[] GetAccountDelimiters()
	{
		return new char[2] { ',', ';' };
	}
}
