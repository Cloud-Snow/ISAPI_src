using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Permissions;
using System.Security.Principal;
using System.Text;
using System.Xml;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents an access control list (ACL).</summary>
/// <typeparam name="T"></typeparam>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPAcl<T> : IEnumerable<SPAce<T>>, IEnumerable
{
	private const string ElementNameAcl = "acl";

	private const string ElementNameAce = "ace";

	private const string ColNameUserOrGroup = "identityName";

	private const string ColNameDisplayName = "displayName";

	private const string ColNameSID = "sid";

	private const string ColNameBinaryId = "binaryId";

	private const string ColNameBinaryIdType = "binaryIdType";

	private const string ColNameAllowRights = "allowRights";

	private const string ColNameDenyRights = "denyRights";

	private Dictionary<string, int> m_AceLookup;

	private Dictionary<string, int> m_AcePrincipalNameLookup;

	private List<SPAce<T>> m_Aces;

	private T m_AnonymousPermissionMask;

	private object[] m_RightsList;

	/// <summary>Gets the number of access control entries (ACEs) in the access control list.</summary>
	/// <returns>A 32-bit integer that indicates the number of ACEs.</returns>
	public int Count => m_Aces.Count;

	/// <summary>Gets the access control entry at the specified index in the access control list.</summary>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public SPAce<T> this[int index] => m_Aces[index];

	/// <summary>Gets the access control entry from the access control list based on the specified principal name.</summary>
	/// <param name="principalName">A string that specifies the name of the principal.</param>
	public SPAce<T> this[string principalName]
	{
		get
		{
			if (principalName != null && m_AcePrincipalNameLookup.TryGetValue(principalName.ToLowerInvariant(), out var value))
			{
				return m_Aces[value];
			}
			return null;
		}
	}

	public T AnonymousPermissionMask
	{
		get
		{
			return m_AnonymousPermissionMask;
		}
		set
		{
			m_AnonymousPermissionMask = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPAcl`1" /> class.</summary>
	public SPAcl()
	{
		Init();
	}

	public SPAcl(SPAcl<T> acl)
	{
		Init();
		if (acl == null)
		{
			throw new ArgumentNullException("acl");
		}
		foreach (SPAce<T> item in acl)
		{
			Add(item.PrincipalName, item.m_DisplayName, item.BinaryIdType, item.BinaryId, item.GrantRightsMask, item.DenyRightsMask);
		}
	}

	internal SPAcl(string persistedAcl)
	{
		Init();
		if (string.IsNullOrEmpty(persistedAcl))
		{
			return;
		}
		XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(persistedAcl))
		{
			DtdProcessing = DtdProcessing.Prohibit
		};
		while (xmlTextReader.Read())
		{
			if (xmlTextReader.NodeType != XmlNodeType.Element || xmlTextReader.Name != "ace")
			{
				continue;
			}
			string attribute = xmlTextReader.GetAttribute("identityName");
			ulong num = Convert.ToUInt64(xmlTextReader.GetAttribute("allowRights"), CultureInfo.InvariantCulture);
			ulong num2 = Convert.ToUInt64(xmlTextReader.GetAttribute("denyRights"), CultureInfo.InvariantCulture);
			string attribute2 = xmlTextReader.GetAttribute("displayName");
			string attribute3 = xmlTextReader.GetAttribute("sid");
			string attribute4 = xmlTextReader.GetAttribute("binaryIdType");
			string attribute5 = xmlTextReader.GetAttribute("binaryId");
			if (string.IsNullOrEmpty(attribute2) && string.IsNullOrEmpty(attribute3))
			{
				Add(attribute, (T)(object)num, (T)(object)num2);
				continue;
			}
			if (!string.IsNullOrEmpty(attribute4) && !string.IsNullOrEmpty(attribute5))
			{
				SPIdentifierType identifierType = (SPIdentifierType)Convert.ToInt32(attribute4, CultureInfo.InvariantCulture);
				byte[] identifier = Convert.FromBase64String(attribute5);
				Add(attribute, attribute2, identifierType, identifier, (T)(object)num, (T)(object)num2);
				continue;
			}
			SPIdentifierType identifierType2 = SPIdentifierType.SecurityIdentifier;
			byte[] identifier2 = null;
			if (!string.IsNullOrEmpty(attribute3))
			{
				identifierType2 = SPIdentifierType.SecurityIdentifier;
				identifier2 = Convert.FromBase64String(attribute3);
			}
			else if (SPClaimEncodingManager.IsEncodedClaim(attribute))
			{
				identifierType2 = SPIdentifierType.UserKey;
				if (!SPClaimEncodingManager.IsEncodedClaimUser(attribute))
				{
					identifier2 = SPUtility.GetBinaryUserId(attribute);
				}
				else
				{
					try
					{
						identifier2 = SPUtility.GetBinaryUserId(attribute);
					}
					catch
					{
						ULS.SendTraceTag(898080u, ULSCat.msoulscat_WSS_Configuration, ULSTraceLevel.High, "SPAce {0} is not properly resolved. This policy will not be effective.", attribute);
						continue;
					}
				}
			}
			Add(attribute, attribute2, identifierType2, identifier2, (T)(object)num, (T)(object)num2);
		}
	}

	static SPAcl()
	{
		bool flag = false;
		try
		{
			flag = Enum.GetUnderlyingType(typeof(T)) == Enum.GetUnderlyingType(typeof(SPBasePermissions));
		}
		catch (ArgumentException)
		{
		}
		if (!flag)
		{
			throw new SPException("The generic type must be an enumeration of unsigned long values.");
		}
	}

	internal string Serialize()
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		XmlTextWriter xmlTextWriter = new XmlTextWriter(new StringWriter(stringBuilder, CultureInfo.InvariantCulture));
		xmlTextWriter.WriteStartElement("acl");
		using (IEnumerator<SPAce<T>> enumerator = GetEnumerator())
		{
			while (enumerator.MoveNext())
			{
				SPAce<T> current = enumerator.Current;
				xmlTextWriter.WriteStartElement("ace");
				xmlTextWriter.WriteAttributeString("identityName", current.PrincipalName);
				xmlTextWriter.WriteAttributeString("displayName", current.m_DisplayName);
				xmlTextWriter.WriteAttributeString("sid", (current.RawSid == null) ? string.Empty : Convert.ToBase64String(current.RawSid));
				xmlTextWriter.WriteAttributeString("binaryIdType", Convert.ToString((int)current.BinaryIdType, CultureInfo.InvariantCulture));
				xmlTextWriter.WriteAttributeString("binaryId", Convert.ToBase64String(current.BinaryId, Base64FormattingOptions.None));
				xmlTextWriter.WriteAttributeString("allowRights", ((ulong)(object)current.GrantRightsMask).ToString(CultureInfo.InvariantCulture));
				xmlTextWriter.WriteAttributeString("denyRights", ((ulong)(object)current.DenyRightsMask).ToString(CultureInfo.InvariantCulture));
				xmlTextWriter.WriteEndElement();
			}
		}
		xmlTextWriter.WriteEndElement();
		return stringBuilder.ToString();
	}

	public bool MigrateUserAccount(string oldPrincipalName, string newPrincipalName)
	{
		return MigrateUserAccount(oldPrincipalName, newPrincipalName, null);
	}

	public bool MigrateUserAccount(string oldPrincipalName, string newPrincipalName, IEnumerable<byte[]> allowedOldBinaryIds)
	{
		SPAce<T> sPAce = this[oldPrincipalName];
		SPAce<T> sPAce2 = this[newPrincipalName];
		if (sPAce == null)
		{
			return false;
		}
		if (sPAce.BinaryId != null && allowedOldBinaryIds != null && sPAce.BinaryId.Length > 0 && !allowedOldBinaryIds.Contains(sPAce.BinaryId, ByteArrayComparer.Comparer))
		{
			return false;
		}
		if (sPAce2 != null)
		{
			Remove(sPAce2);
		}
		SPAce<T> value = CreateAce(newPrincipalName, sPAce.GrantRightsMask, sPAce.DenyRightsMask);
		m_Aces[m_AcePrincipalNameLookup[sPAce.PrincipalName]] = value;
		UpdateDictionaries();
		return true;
	}

	public SPAce<T> Add(SPAce<T> ace)
	{
		return Add(ace.PrincipalName, ace.m_DisplayName, ace.BinaryIdType, ace.BinaryId, ace.GrantRightsMask, ace.DenyRightsMask);
	}

	/// <summary>Adds a new access control entry (ACE) to the access control list, overwriting any existing ACE for the specified principal based on the specified principal name, granted rights, and denied rights.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPAce`1" /> object that represents the new ACE.</returns>
	/// <param name="principalName">A string that contains the name of the principal.</param>
	/// <param name="grantRightsMask">An object that represents the rights to be granted.</param>
	/// <param name="denyRightsMask">An object that represents the rights to be denied.</param>
	public SPAce<T> Add(string principalName, T grantRightsMask, T denyRightsMask)
	{
		SPAce<T> ace = CreateAce(principalName, grantRightsMask, denyRightsMask);
		return Add(ace);
	}

	public SPAce<T> Add(string principalName, T grantRightsMask, T denyRightsMask, SPSite scopeSite)
	{
		SPAce<T> result = null;
		if (scopeSite != null)
		{
			ULS.SendTraceTag(6636121u, ULSCat.msoulscat_WSS_Configuration, ULSTraceLevel.Verbose, "Resolving ACE using site-scoped AD lookup");
			try
			{
				SPClaimsOperationContext context = SPClaimsOperationContext.Create(scopeSite);
				using (new SPClaimsOperationContextScope(context))
				{
					result = Add(principalName, grantRightsMask, denyRightsMask);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6636122u, ULSCat.msoulscat_WSS_Configuration, ULSTraceLevel.Medium, "Unable to resolve ACE using site-scoped AD lookup: <name>{0}</name>. Exception: {1}", principalName, ex);
			}
		}
		else
		{
			ULS.SendTraceTag(6636123u, ULSCat.msoulscat_WSS_Configuration, ULSTraceLevel.Medium, "Resolving ACE using network-wide lookup");
			result = Add(principalName, grantRightsMask, denyRightsMask);
		}
		return result;
	}

	/// <summary>Adds a new access control entry (ACE) to the access control list, overwriting any existing ACE for the specified principal based on the specified principal name, principal display name, security identifier, granted rights, and denied rights.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPAce`1" /> object that represents the new ACE.</returns>
	/// <param name="principalName">A string that contains the login name of the principal.</param>
	/// <param name="displayName">A string that contains the display name of the principal.</param>
	/// <param name="securityIdentifier">A byte array that contains the security identifier bytes for a Windows principal.</param>
	/// <param name="grantRightsMask">An object that represents the rights to be granted.</param>
	/// <param name="denyRightsMask">An object that represents the rights to be denied.</param>
	public SPAce<T> Add(string principalName, string displayName, byte[] securityIdentifier, T grantRightsMask, T denyRightsMask)
	{
		SPIdentifierType sPIdentifierType = SPIdentifierType.SecurityIdentifier;
		byte[] array = null;
		if (securityIdentifier != null)
		{
			sPIdentifierType = SPIdentifierType.SecurityIdentifier;
			array = securityIdentifier;
		}
		else
		{
			sPIdentifierType = SPIdentifierType.UserKey;
			array = SPUtility.GetBinaryUserId(principalName);
			ULS.SendTraceTag(898081u, ULSCat.msoulscat_WSS_Configuration, ULSTraceLevel.Verbose, "SPAce PrincipalName {0} user key lookup has been successful.", principalName);
		}
		SPAce<T> ace = CreateAce(principalName, displayName, sPIdentifierType, array, grantRightsMask, denyRightsMask);
		return Add(ace);
	}

	public SPAce<T> Add(string principalName, string displayName, SPIdentifierType identifierType, byte[] identifier, T grantRightsMask, T denyRightsMask)
	{
		if (identifier == null)
		{
			throw new ArgumentNullException("identifier");
		}
		SPAce<T> sPAce = CreateAce(principalName, displayName, identifierType, identifier, grantRightsMask, denyRightsMask);
		if (!m_AceLookup.TryGetValue(sPAce.Id, out var value))
		{
			m_Aces.Add(sPAce);
			int value2 = m_Aces.Count - 1;
			m_AceLookup[sPAce.Id] = value2;
			m_AcePrincipalNameLookup[sPAce.PrincipalName] = value2;
		}
		else
		{
			sPAce = this[value];
			sPAce.GrantRightsMask = grantRightsMask;
			sPAce.DenyRightsMask = denyRightsMask;
		}
		m_RightsList = null;
		OnAdd(sPAce);
		return sPAce;
	}

	/// <summary>Clears the access control list.</summary>
	public void Clear()
	{
		m_Aces.Clear();
		UpdateDictionaries();
	}

	/// <summary>Performs an access check to determine if the current user has the specified permissions.</summary>
	/// <returns>true if the user has the permissions; otherwise, false.</returns>
	/// <param name="permissions">An object that represents the permissions to check.</param>
	public bool DoesUserHavePermissions(T permissions)
	{
		ulong num = Convert.ToUInt64(permissions, CultureInfo.InvariantCulture);
		return (num & CalculatePermissions()) == num;
	}

	/// <summary>Returns the effective permissions for the current user.</summary>
	/// <returns>An object that represents the effective permissions for the user.</returns>
	public T EffectivePermissions()
	{
		ulong value = CalculatePermissions();
		return (T)Enum.ToObject(typeof(T), value);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator IEnumerable.GetEnumerator()
	{
		return m_Aces.GetEnumerator();
	}

	/// <summary>Returns an enumerator that can be used to iterate through the collection.</summary>
	/// <returns>A System.Collections.Generic.IEnumerator interface that can be used to iterate through the collection.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<SPAce<T>> GetEnumerator()
	{
		return m_Aces.GetEnumerator();
	}

	/// <summary>Removes the specified principal from the access control list based on the specified principal name.</summary>
	/// <param name="principalName">A string that contains the name of the principal to remove.</param>
	public void Remove(string principalName)
	{
		if (principalName == null)
		{
			throw new ArgumentNullException("principalName");
		}
		try
		{
			int index = m_AcePrincipalNameLookup[principalName.ToLowerInvariant()];
			m_Aces.RemoveAt(index);
			UpdateDictionaries();
		}
		catch (KeyNotFoundException)
		{
			throw new SPException(SPResource.GetString("PolicyUserNotFound"));
		}
	}

	/// <summary>Removes the specified principal from the access control list based on the specified access control entry (ACE).</summary>
	/// <param name="ace">An <see cref="T:Microsoft.SharePoint.Administration.SPAce`1" /> object that represents the ACE to remove.</param>
	public void Remove(SPAce<T> ace)
	{
		if (ace == null)
		{
			throw new ArgumentNullException("ace");
		}
		Remove(ace.PrincipalName);
	}

	protected virtual void OnAdd(SPAce<T> ace)
	{
	}

	[Obsolete("Use a constructor to initialize SPAcl in a derived class.")]
	protected void Init()
	{
		m_AceLookup = new Dictionary<string, int>();
		m_AcePrincipalNameLookup = new Dictionary<string, int>();
		m_Aces = new List<SPAce<T>>();
	}

	protected virtual ulong CalculatePermissions()
	{
		ulong pPermGrant = 0uL;
		ulong pPermDeny = 0uL;
		object pvarAcl = ConstructRightsList();
		if (SPUtilityInternal.CurrentUserIdentity.IsAuthenticated)
		{
			using (SPRequestAny sPRequestAny = SPFarm.RequestAuthAny)
			{
				sPRequestAny.Request.CalculatePermissionsForCurrentThread(ref pvarAcl, bOnlyAces: true, out pPermGrant, out pPermDeny, out var _, out var _);
			}
			return pPermGrant & ~pPermDeny;
		}
		if (AnonymousPermissionMask != null)
		{
			return Convert.ToUInt64(AnonymousPermissionMask, CultureInfo.InvariantCulture);
		}
		return 0uL;
	}

	private object[] ConstructRightsList()
	{
		if (m_RightsList != null)
		{
			return m_RightsList;
		}
		int capacity = Count * SPPolicyCollection.PolicyCacheFieldsPerPrincipal;
		List<object> list = new List<object>(capacity);
		foreach (SPAce<T> ace in m_Aces)
		{
			list.Add(ace.BinaryId);
			list.Add(0);
			list.Add(ace.GrantRightsMask);
			list.Add(ace.DenyRightsMask);
			ConstructAceForClaimsOrWindows(list, ace);
		}
		m_RightsList = list.ToArray();
		return m_RightsList;
	}

	private void ConstructAceForClaimsOrWindows(List<object> retval, SPAce<T> ace)
	{
		try
		{
			byte[] array = null;
			if (ace.IsWindowsAuthenticationMode)
			{
				bool flag = PeopleEditor.SidIsGroup(ace.BinaryId);
				if (flag)
				{
					SPClaimProviderConvertUserToClaim sPClaimProviderConvertUserToClaim = new SPClaimProviderConvertUserToClaim();
					SPClaim sPClaim = sPClaimProviderConvertUserToClaim.ConvertWindowsSidToClaim(SPClaimProviderManager.Local, ace.RawSid, flag);
					if (sPClaim != null && SPClaimEncodingManager.IsClaimEncodable(sPClaim))
					{
						string fullName = SPClaimEncodingManager.EncodeClaim(sPClaim);
						array = SPUtility.GetBinaryUserId(fullName);
					}
				}
				else
				{
					string fullUserKeyFromUserSid = SPActiveDirectoryClaimProvider.GetFullUserKeyFromUserSid(ace.StringSid);
					array = SPUtility.ByteArrayFromString(fullUserKeyFromUserSid);
				}
			}
			else
			{
				string text = null;
				array = null;
				if (SPIdentifierType.UserKey == ace.BinaryIdType && ace.BinaryId != null)
				{
					text = SPUtility.StringFromByteArray(ace.BinaryId);
					array = SPClaimProviderConvertUserFromClaim.ConvertWindowsClaimToBinarySid(text);
				}
				else if (SPClaimEncodingManager.IsEncodedClaim(ace.PrincipalName))
				{
					if (!SPClaimEncodingManager.IsEncodedClaimUser(ace.PrincipalName))
					{
						array = SPClaimProviderConvertUserFromClaim.ConvertWindowsClaimToBinarySid(ace.PrincipalName);
					}
					else
					{
						try
						{
							array = SPUtility.GetBinaryUserId(ace.PrincipalName);
						}
						catch
						{
							ULS.SendTraceTag(898082u, ULSCat.msoulscat_WSS_Configuration, ULSTraceLevel.High, "SPAce {0} is not properly resolved. This policy will not be effective.", ace.PrincipalName);
						}
					}
				}
				if (array == null)
				{
					string b = SPAllUserClaimProvider.CreateAuthenticatedUserClaim(authenticated: true).ToEncodedString();
					if (string.Equals(ace.PrincipalName, b, StringComparison.OrdinalIgnoreCase))
					{
						SecurityIdentifier securityIdentifier = new SecurityIdentifier(WellKnownSidType.AuthenticatedUserSid, null);
						array = new byte[securityIdentifier.BinaryLength];
						securityIdentifier.GetBinaryForm(array, 0);
					}
				}
			}
			if (array != null)
			{
				retval.Add(array);
				retval.Add(0);
				retval.Add(ace.GrantRightsMask);
				retval.Add(ace.DenyRightsMask);
			}
		}
		catch (Exception ex)
		{
			string text2 = null;
			try
			{
				text2 = ace.PrincipalName;
			}
			catch
			{
			}
			ULS.SendTraceTag(1680879980u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "SPAcl.ConstructRightsList() encountered an invalid principal, skipped: {0}, Exception: {1}.", text2, ex);
		}
	}

	private void UpdateDictionaries()
	{
		m_AceLookup.Clear();
		m_AcePrincipalNameLookup.Clear();
		m_RightsList = null;
		for (int i = 0; i < m_Aces.Count; i++)
		{
			SPAce<T> sPAce = m_Aces[i];
			m_AceLookup[sPAce.Id] = i;
			m_AcePrincipalNameLookup[sPAce.PrincipalName] = i;
		}
	}

	private SPAce<T> CreateAce(string principalName, T grantRightsMask, T denyRightsMask)
	{
		string displayName = string.Empty;
		SPIdentifierType identifierType = SPIdentifierType.SecurityIdentifier;
		byte[] sidBytes = null;
		principalName = SPSecurity.ResolveUser(principalName, ref displayName, ref sidBytes);
		if (sidBytes == null)
		{
			identifierType = SPIdentifierType.UserKey;
			sidBytes = SPUtility.GetBinaryUserId(principalName);
			if (sidBytes == null)
			{
				throw new SPException(SPResource.GetString("PolicyUserNotFound"));
			}
		}
		return CreateAce(principalName, displayName, identifierType, sidBytes, grantRightsMask, denyRightsMask);
	}

	private SPAce<T> CreateAce(string principalName, string displayName, SPIdentifierType identifierType, byte[] identifier, T grantRightsMask, T denyRightsMask)
	{
		SPAce<T> sPAce = new SPAce<T>(principalName, displayName, identifierType, identifier);
		sPAce.GrantRightsMask = grantRightsMask;
		sPAce.DenyRightsMask = denyRightsMask;
		return sPAce;
	}
}
