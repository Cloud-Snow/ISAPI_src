using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.IdentityModel.Claims;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration.Claims;

[Guid("8990FD20-76A5-486d-84B1-489D58B820D9")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SPClaimEncodingManager : SPPersistedObject, IBackupRestore
{
	internal abstract class Encoding : SPAutoSerializingObject
	{
		private const int StartIndex = 500;

		[Persisted]
		private int m_NextIndex;

		[Persisted]
		protected Hashtable m_EncodingScheme;

		protected Hashtable m_ReverseEncodingScheme;

		[Persisted]
		protected bool m_Initialized;

		public Encoding()
		{
			m_ReverseEncodingScheme = new Hashtable();
		}

		protected internal Encoding(bool initialize)
		{
			m_EncodingScheme = new Hashtable();
			m_ReverseEncodingScheme = new Hashtable();
			m_NextIndex = 500;
			if (initialize)
			{
				Initialize();
			}
		}

		protected override void OnDeserialization()
		{
			foreach (DictionaryEntry item in m_EncodingScheme)
			{
				m_ReverseEncodingScheme[item.Value] = item.Key;
			}
		}

		private int GetNextSafeIndex()
		{
			m_NextIndex = GenerateNextSafeIndex(m_NextIndex);
			return m_NextIndex;
		}

		protected bool IsValueInScheme(string value)
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			if (string.IsNullOrEmpty(value))
			{
				throw new ArgumentException(null, "value");
			}
			return m_EncodingScheme.ContainsValue(value);
		}

		protected bool IsKeyInScheme(int key)
		{
			return m_EncodingScheme.ContainsKey(key);
		}

		protected bool IsValidKey(int key)
		{
			bool result = false;
			if (key < 500)
			{
				result = false;
			}
			else
			{
				int num = GenerateNextSafeIndex(key - 1);
				if (num == key)
				{
					result = true;
				}
			}
			return result;
		}

		protected bool AddValueToScheme(string value)
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			bool result = false;
			if (!m_EncodingScheme.ContainsValue(value))
			{
				int nextSafeIndex = GetNextSafeIndex();
				m_EncodingScheme[nextSafeIndex] = value;
				result = true;
			}
			return result;
		}

		protected bool AddValueToScheme(int key, string value)
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			if (m_EncodingScheme.ContainsKey(key))
			{
				string text = m_EncodingScheme[key] as string;
				if (!string.IsNullOrEmpty(text) && string.Equals(value, text, StringComparison.OrdinalIgnoreCase))
				{
					return false;
				}
			}
			if (m_EncodingScheme.ContainsKey(key))
			{
				throw new ArgumentException(null, "key");
			}
			if (m_EncodingScheme.ContainsValue(value))
			{
				throw new ArgumentException(null, "value");
			}
			m_EncodingScheme[key] = value;
			return true;
		}

		public static string DecodeForFormsClaimsSafety(string input)
		{
			if (input == null)
			{
				throw new ArgumentNullException("input");
			}
			string text = input;
			text = text.Replace("%2C", ",");
			text = text.Replace("%2c", ",");
			text = text.Replace("%3A", ":");
			text = text.Replace("%3a", ":");
			text = text.Replace("%3B", ";");
			text = text.Replace("%3b", ";");
			text = text.Replace("%0A", "\n");
			text = text.Replace("%0a", "\n");
			text = text.Replace("%0D", "\r");
			text = text.Replace("%0d", "\r");
			text = text.Replace("%7C", new string(new char[1] { '|' }));
			text = text.Replace("%7c", new string(new char[1] { '|' }));
			return text.Replace("%25", "%");
		}

		public static string EncodeForFormsClaimsSafety(string input)
		{
			if (input == null)
			{
				throw new ArgumentNullException("input");
			}
			string text = input;
			text = text.Replace("%", "%25");
			text = text.Replace(",", "%2C");
			text = text.Replace(":", "%3A");
			text = text.Replace(";", "%3B");
			text = text.Replace("\n", "%0A");
			text = text.Replace("\r", "%0D");
			return text.Replace(new string(new char[1] { '|' }), "%7C");
		}

		private int GenerateNextSafeIndex(int index)
		{
			int num = 0;
			if (index >= 32)
			{
				num = ((32 <= index && index < 55295) ? (index + 1) : ((55295 <= index && index < 57343) ? 57344 : ((57344 <= index && index < 65533) ? (index + 1) : ((65533 <= index && index < 65536) ? 65536 : ((65536 > index || index >= 1114111) ? (-1) : (index + 1))))));
			}
			else if (index < 9)
			{
				num = 9;
			}
			else if (9 <= index)
			{
				num = 32;
			}
			char c = (char)num;
			if (c == ':' || c == ',' || c == ';' || c == '|' || char.IsWhiteSpace(c) || char.IsUpper(c) || m_EncodingScheme.ContainsKey(num))
			{
				num = GenerateNextSafeIndex(num);
			}
			return num;
		}

		public virtual bool Initialize()
		{
			bool flag = false;
			if (!m_Initialized)
			{
				m_Initialized = true;
				return true;
			}
			return false;
		}

		public abstract bool Refresh(SPClaimProviderManager manager);

		public virtual int EncodeValue(string value)
		{
			int result = -1;
			if (m_ReverseEncodingScheme.ContainsKey(value))
			{
				result = (int)m_ReverseEncodingScheme[value];
			}
			return result;
		}

		public virtual string DecodeValue(int encodedValue)
		{
			if (!m_EncodingScheme.ContainsKey(encodedValue))
			{
				throw new ArgumentException(null, "encodedValue");
			}
			return (string)m_EncodingScheme[encodedValue];
		}

		public IEnumerable<KeyValuePair<char, string>> GetEncodings()
		{
			foreach (DictionaryEntry entry in m_EncodingScheme)
			{
				DictionaryEntry dictionaryEntry = entry;
				int intValue = (int)dictionaryEntry.Key;
				char charValue = (char)intValue;
				DictionaryEntry dictionaryEntry2 = entry;
				yield return new KeyValuePair<char, string>(charValue, (string)dictionaryEntry2.Value);
			}
		}
	}

	internal sealed class ClaimsTypeEncoding : Encoding
	{
		public static Dictionary<char, string> BasicClaimTypes
		{
			get
			{
				Dictionary<char, string> dictionary = new Dictionary<char, string>();
				dictionary.Add('!', SPClaimTypes.IdentityProvider);
				dictionary.Add('"', SPClaimTypes.UserIdentifier);
				dictionary.Add('#', SPClaimTypes.UserLogonName);
				dictionary.Add('$', SPClaimTypes.DistributionListClaimType);
				dictionary.Add('%', SPClaimTypes.FarmId);
				dictionary.Add('&', "http://schemas.microsoft.com/sharepoint/2009/08/claims/processidentitysid");
				dictionary.Add('\'', "http://schemas.microsoft.com/sharepoint/2009/08/claims/processidentitylogonname");
				dictionary.Add('(', SPClaimTypes.IsAuthenticated);
				dictionary.Add(')', "http://schemas.microsoft.com/ws/2008/06/identity/claims/primarysid");
				dictionary.Add('*', "http://schemas.microsoft.com/ws/2008/06/identity/claims/primarygroupsid");
				dictionary.Add('+', "http://schemas.microsoft.com/ws/2008/06/identity/claims/groupsid");
				dictionary.Add('-', "http://schemas.microsoft.com/ws/2008/06/identity/claims/role");
				dictionary.Add('.', ClaimTypes.Anonymous);
				dictionary.Add('/', ClaimTypes.Authentication);
				dictionary.Add('0', ClaimTypes.AuthorizationDecision);
				dictionary.Add('1', ClaimTypes.Country);
				dictionary.Add('2', ClaimTypes.DateOfBirth);
				dictionary.Add('3', ClaimTypes.DenyOnlySid);
				dictionary.Add('4', ClaimTypes.Dns);
				dictionary.Add('5', ClaimTypes.Email);
				dictionary.Add('6', ClaimTypes.Gender);
				dictionary.Add('7', ClaimTypes.GivenName);
				dictionary.Add('8', ClaimTypes.Hash);
				dictionary.Add('9', ClaimTypes.HomePhone);
				dictionary.Add('<', ClaimTypes.Locality);
				dictionary.Add('=', ClaimTypes.MobilePhone);
				dictionary.Add('>', ClaimTypes.Name);
				dictionary.Add('?', ClaimTypes.NameIdentifier);
				dictionary.Add('@', ClaimTypes.OtherPhone);
				dictionary.Add('[', ClaimTypes.PostalCode);
				dictionary.Add('\\', ClaimTypes.PPID);
				dictionary.Add(']', ClaimTypes.Rsa);
				dictionary.Add('^', ClaimTypes.Sid);
				dictionary.Add('_', ClaimTypes.Spn);
				dictionary.Add('`', ClaimTypes.StateOrProvince);
				dictionary.Add('a', ClaimTypes.StreetAddress);
				dictionary.Add('b', ClaimTypes.Surname);
				dictionary.Add('c', ClaimTypes.System);
				dictionary.Add('d', ClaimTypes.Thumbprint);
				dictionary.Add('e', ClaimTypes.Upn);
				dictionary.Add('f', ClaimTypes.Uri);
				dictionary.Add('g', ClaimTypes.Webpage);
				dictionary.Add('h', SPClaimTypes.ProviderUserKey);
				dictionary.Add('i', SPClaimTypes.NameId);
				dictionary.Add('j', SPClaimTypes.UserPrincipalName);
				dictionary.Add('k', SPClaimTypes.NameIdIssuer);
				dictionary.Add('l', SPClaimTypes.SMTP);
				dictionary.Add('m', SPClaimTypes.SIP);
				dictionary.Add('n', SPClaimTypes.ClaimProviderContext);
				dictionary.Add('o', SPClaimTypes.ModernGroupClaimType);
				dictionary.Add('p', SPClaimTypes.FederatedDirectoryUserId);
				dictionary.Add('q', SPClaimTypes.AlternativeNameId);
				dictionary.Add('r', SPClaimTypes.AlternativeNameIdIssuer);
				dictionary.Add('s', SPClaimTypes.ReleaseProgram);
				return dictionary;
			}
		}

		public ClaimsTypeEncoding()
		{
		}

		internal ClaimsTypeEncoding(bool initialize)
			: base(initialize)
		{
		}

		public override bool Initialize()
		{
			bool flag = false;
			foreach (KeyValuePair<char, string> basicClaimType in BasicClaimTypes)
			{
				if (AddValueToScheme(basicClaimType.Key, basicClaimType.Value))
				{
					flag = true;
				}
			}
			return flag || base.Initialize();
		}

		public override bool Refresh(SPClaimProviderManager manager)
		{
			bool flag = false;
			if (!m_Initialized)
			{
				flag = flag || Initialize();
			}
			foreach (SPClaimProviderDefinition claimProvider in manager.ClaimProviders)
			{
				if (!claimProvider.IsEnabled)
				{
					continue;
				}
				string[] array = claimProvider.ClaimProvider.ClaimTypes();
				foreach (string value in array)
				{
					if (!m_EncodingScheme.ContainsValue(value) && AddValueToScheme(value))
					{
						flag = true;
					}
				}
			}
			foreach (SPTrustedClaimProvider trustedClaimProvider in manager.TrustedClaimProviders)
			{
				string[] array2 = trustedClaimProvider.ClaimTypes();
				foreach (string value2 in array2)
				{
					if (!m_EncodingScheme.ContainsValue(value2) && AddValueToScheme(value2))
					{
						flag = true;
					}
				}
			}
			return flag;
		}

		public bool IsClaimTypeRegistered(string claimType)
		{
			if (claimType == null)
			{
				throw new ArgumentNullException("claimType");
			}
			if (string.IsNullOrEmpty(claimType))
			{
				throw new ArgumentException(null, "claimType");
			}
			return IsValueInScheme(claimType);
		}

		public bool IsEncodingCharacterAssigned(char encodingCharacter)
		{
			return IsKeyInScheme(encodingCharacter);
		}

		public bool IsEncodingCharacterValid(char encodingCharacter)
		{
			return IsValidKey(encodingCharacter);
		}

		public void AddEncodingForClaimType(char encodingCharacter, string claimType)
		{
			if (claimType == null)
			{
				throw new ArgumentNullException("claimType");
			}
			if (string.IsNullOrEmpty(claimType))
			{
				throw new ArgumentException(null, "claimType");
			}
			if (IsEncodingCharacterAssigned(encodingCharacter))
			{
				throw new ArgumentException(null, "encodingCharacter");
			}
			if (!IsEncodingCharacterValid(encodingCharacter))
			{
				throw new ArgumentException(null, "encodingCharacter");
			}
			AddValueToScheme(encodingCharacter, claimType);
		}
	}

	internal sealed class ClaimsValueTypeEncoding : Encoding
	{
		public static Dictionary<char, string> BasicClaimValueTypes
		{
			get
			{
				Dictionary<char, string> dictionary = new Dictionary<char, string>();
				dictionary.Add('!', "http://www.w3.org/2001/XMLSchema#base64Binary");
				dictionary.Add('"', "http://www.w3.org/2001/XMLSchema#boolean");
				dictionary.Add('#', "http://www.w3.org/2001/XMLSchema#date");
				dictionary.Add('$', "http://www.w3.org/2001/XMLSchema#dateTime");
				dictionary.Add('%', "http://www.w3.org/TR/2002/WD-xquery-operators-20020816#dayTimeDuration");
				dictionary.Add('&', "http://www.w3.org/2001/XMLSchema#double");
				dictionary.Add('\'', "http://www.w3.org/2000/09/xmldsig#DSAKeyValue");
				dictionary.Add('(', "http://www.w3.org/2001/XMLSchema#hexBinary");
				dictionary.Add(')', "http://www.w3.org/2001/XMLSchema#integer");
				dictionary.Add('*', "http://www.w3.org/2000/09/xmldsig#KeyInfo");
				dictionary.Add('+', "urn:oasis:names:tc:xacml:1.0:data-type:rfc822Name");
				dictionary.Add('-', "http://www.w3.org/2000/09/xmldsig#RSAKeyValue");
				dictionary.Add('.', "http://www.w3.org/2001/XMLSchema#string");
				dictionary.Add('/', "http://www.w3.org/2001/XMLSchema#time");
				dictionary.Add('0', "urn:oasis:names:tc:xacml:1.0:data-type:x500Name");
				dictionary.Add('1', "http://www.w3.org/TR/2002/WD-xquery-operators-20020816#yearMonthDuration");
				return dictionary;
			}
		}

		public ClaimsValueTypeEncoding()
		{
		}

		internal ClaimsValueTypeEncoding(bool initialize)
			: base(initialize)
		{
		}

		public override bool Initialize()
		{
			bool flag = false;
			foreach (KeyValuePair<char, string> basicClaimValueType in BasicClaimValueTypes)
			{
				if (AddValueToScheme(basicClaimValueType.Key, basicClaimValueType.Value))
				{
					flag = true;
				}
			}
			return flag || base.Initialize();
		}

		public override bool Refresh(SPClaimProviderManager manager)
		{
			bool flag = false;
			if (!m_Initialized)
			{
				flag = flag || Initialize();
			}
			foreach (SPClaimProviderDefinition claimProvider in manager.ClaimProviders)
			{
				if (!claimProvider.IsEnabled)
				{
					continue;
				}
				string[] array = claimProvider.ClaimProvider.ClaimValueTypes();
				foreach (string value in array)
				{
					if (!m_EncodingScheme.ContainsValue(value) && AddValueToScheme(value))
					{
						flag = true;
					}
				}
			}
			foreach (SPTrustedClaimProvider trustedClaimProvider in manager.TrustedClaimProviders)
			{
				string[] array2 = trustedClaimProvider.ClaimValueTypes();
				foreach (string value2 in array2)
				{
					if (!m_EncodingScheme.ContainsValue(value2) && AddValueToScheme(value2))
					{
						flag = true;
					}
				}
			}
			return flag;
		}
	}

	internal const string ObjectName = "ClaimEncodingManager";

	private const char ClaimEncodingSeperator = '|';

	private const int MaxEncodedClaimSize = 500;

	[Persisted]
	private ClaimsTypeEncoding m_ClaimTypeEncoding;

	[Persisted]
	private ClaimsValueTypeEncoding m_ClaimValueTypeEncoding;

	public static SPClaimEncodingManager Local
	{
		get
		{
			SPFarm local = SPFarm.Local;
			if (null == local)
			{
				throw new InvalidOperationException(SPResource.GetString("NoFarmObject"));
			}
			SPSecurityTokenService local2 = SPSecurityTokenService.Local;
			if (null == local2)
			{
				throw new InvalidOperationException(SPResource.GetString("NoSecurityTokenServiceObject"));
			}
			SPClaimEncodingManager sPClaimEncodingManager = local.GetObject("ClaimEncodingManager", local2.Id, typeof(SPClaimEncodingManager)) as SPClaimEncodingManager;
			if (null == sPClaimEncodingManager)
			{
				throw new InvalidOperationException(SPResource.GetString("NoClaimEncodingManagerObject"));
			}
			return sPClaimEncodingManager;
		}
	}

	private ClaimsTypeEncoding ClaimsTypeEncodingObject => m_ClaimTypeEncoding;

	private ClaimsValueTypeEncoding ClaimsValueTypeEncodingObject => m_ClaimValueTypeEncoding;

	bool IBackupRestore.CanRenameOnRestore
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return false;
		}
	}

	bool IBackupRestore.CanSelectForBackup
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return true;
		}
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		set
		{
		}
	}

	bool IBackupRestore.CanSelectForRestore
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return true;
		}
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		set
		{
		}
	}

	ulong IBackupRestore.DiskSizeRequired
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return 0uL;
		}
	}

	Guid IBackupRestore.Id
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return base.Id;
		}
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		set
		{
			base.Id = value;
		}
	}

	string IBackupRestore.Name
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return base.Name;
		}
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		set
		{
			base.Name = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SPClaimEncodingManager()
	{
	}

	internal SPClaimEncodingManager(SPPersistedObject parent)
		: base("ClaimEncodingManager", parent)
	{
		m_ClaimTypeEncoding = new ClaimsTypeEncoding(initialize: true);
		m_ClaimValueTypeEncoding = new ClaimsValueTypeEncoding(initialize: true);
	}

	private static bool IsClaimValueEncodable(string claimValue, int maxLength)
	{
		bool result = true;
		if (Encoding.EncodeForFormsClaimsSafety(claimValue).Length > maxLength)
		{
			result = false;
		}
		return result;
	}

	private static string EncodeClaimValue(string claimValue, int maxLength)
	{
		string text = Encoding.EncodeForFormsClaimsSafety(claimValue);
		if (text.Length > maxLength)
		{
			throw new ArgumentException(null, "claimValue");
		}
		return text;
	}

	private static bool TryEncodeClaimValue(string claimValue, int maxLength, out string encodedClaimValue)
	{
		bool flag = false;
		encodedClaimValue = null;
		try
		{
			if (claimValue == null)
			{
				return false;
			}
			encodedClaimValue = Encoding.EncodeForFormsClaimsSafety(claimValue);
			if (encodedClaimValue.Length > maxLength)
			{
				encodedClaimValue = null;
				return false;
			}
			return true;
		}
		catch (Exception)
		{
			return false;
		}
	}

	private static string DecodeClaimValue(string encodedValue)
	{
		return Encoding.DecodeForFormsClaimsSafety(encodedValue);
	}

	private static bool IsOriginalIssuerEncodable(string originalIssuer)
	{
		return SPOriginalIssuers.IsValidIssuer(originalIssuer);
	}

	private static void EncodeOriginalIssuer(string originalIssuer, out char originalIssuerIndex, out string originalIssuerEncoded)
	{
		SPOriginalIssuerType issuerType = SPOriginalIssuers.GetIssuerType(originalIssuer);
		originalIssuerEncoded = string.Empty;
		switch (issuerType)
		{
		case SPOriginalIssuerType.SecurityTokenService:
		case SPOriginalIssuerType.Windows:
			originalIssuerEncoded = string.Empty;
			break;
		case SPOriginalIssuerType.ClaimProvider:
		case SPOriginalIssuerType.Forms:
		case SPOriginalIssuerType.TrustedProvider:
			originalIssuerEncoded = SPOriginalIssuers.GetIssuerIdentifier(originalIssuer);
			break;
		default:
			throw new ArgumentException(null, "originalIssuer");
		}
		originalIssuerIndex = (char)issuerType;
	}

	private static bool TryEncodeOriginalIssuer(string originalIssuer, out char originalIssuerIndex, out string originalIssuerEncoded)
	{
		bool flag = false;
		originalIssuerEncoded = string.Empty;
		originalIssuerIndex = ' ';
		try
		{
			if (string.IsNullOrEmpty(originalIssuer))
			{
				return false;
			}
			SPOriginalIssuerType issuerType = SPOriginalIssuers.GetIssuerType(originalIssuer);
			originalIssuerEncoded = string.Empty;
			switch (issuerType)
			{
			case SPOriginalIssuerType.SecurityTokenService:
			case SPOriginalIssuerType.Windows:
				originalIssuerEncoded = string.Empty;
				originalIssuerIndex = (char)issuerType;
				return true;
			case SPOriginalIssuerType.ClaimProvider:
			case SPOriginalIssuerType.Forms:
			case SPOriginalIssuerType.TrustedProvider:
				originalIssuerEncoded = SPOriginalIssuers.GetIssuerIdentifier(originalIssuer);
				originalIssuerIndex = (char)issuerType;
				return true;
			default:
				return false;
			}
		}
		catch (Exception)
		{
			return false;
		}
	}

	private static string DecodeOriginalIssuer(char originalIssuerIndex, string originalIssuerEncoded)
	{
		return SPOriginalIssuers.Format((SPOriginalIssuerType)originalIssuerIndex, originalIssuerEncoded);
	}

	public static IEnumerable<KeyValuePair<char, string>> GetClaimTypeEncodings()
	{
		SPClaimEncodingManager local = Local;
		return local.ClaimsTypeEncodingObject.GetEncodings();
	}

	public static void AddEncodingForClaimType(char encodingCharacter, string claimType)
	{
		if (claimType == null)
		{
			throw new ArgumentNullException("claimType");
		}
		if (string.IsNullOrEmpty(claimType))
		{
			throw new ArgumentException(SPResource.GetString("ArgumentIsEmptyString"), "claimType");
		}
		SPClaimEncodingManager local = Local;
		local.ClaimsTypeEncodingObject.AddEncodingForClaimType(encodingCharacter, claimType);
	}

	public static char GetEncodingForClaimType(string claimType)
	{
		if (claimType == null)
		{
			throw new ArgumentNullException("claimType");
		}
		if (string.IsNullOrEmpty(claimType))
		{
			throw new ArgumentException(SPResource.GetString("ArgumentIsEmptyString"), "claimType");
		}
		SPClaimEncodingManager local = Local;
		int num = local.ClaimsTypeEncodingObject.EncodeValue(claimType);
		if (-1 == num)
		{
			throw new ArgumentException(null, "claimType");
		}
		return (char)num;
	}

	public static string GetClaimTypeForEncoding(char encodingValue)
	{
		SPClaimEncodingManager local = Local;
		return local.ClaimsTypeEncodingObject.DecodeValue(encodingValue);
	}

	public static bool IsClaimEncodable(SPClaim claim)
	{
		if (claim == null)
		{
			throw new ArgumentNullException("claim");
		}
		return IsClaimEncodable(claim.ClaimType, claim.Value, claim.ValueType, claim.OriginalIssuer);
	}

	public static bool IsClaimEncodable(string claimType, string claimValue, string claimValueType, string claimOriginalIssuer)
	{
		bool flag = true;
		if (claimType == null)
		{
			throw new ArgumentNullException("claimType");
		}
		if (claimValue == null)
		{
			throw new ArgumentNullException("claimValue");
		}
		if (claimValueType == null)
		{
			throw new ArgumentNullException("claimValueType");
		}
		if (claimOriginalIssuer == null)
		{
			throw new ArgumentNullException("claimOriginalIssuer");
		}
		SPClaimEncodingManager local = Local;
		if (SPClaimTypes.Equals(SPClaimTypes.UserIdentifier, claimType))
		{
			return false;
		}
		if (SPClaimTypes.Equals("http://schemas.xmlsoap.org/ws/2005/05/identity/claims/name", claimType))
		{
			return false;
		}
		if (SPClaimTypes.Equals(SPClaimTypes.ProviderUserKey, claimType))
		{
			return false;
		}
		if (-1 == local.ClaimsTypeEncodingObject.EncodeValue(claimType) || -1 == local.ClaimsValueTypeEncodingObject.EncodeValue(claimValueType) || !IsOriginalIssuerEncodable(claimOriginalIssuer))
		{
			return false;
		}
		EncodeOriginalIssuer(claimOriginalIssuer, out var originalIssuerIndex, out var originalIssuerEncoded);
		int maxLength = CalculateMaximumEncodedClaimValueSize(originalIssuerIndex, originalIssuerEncoded);
		return IsClaimValueEncodable(claimValue, maxLength);
	}

	public static string EncodeClaim(SPClaim claim)
	{
		if (claim == null)
		{
			throw new ArgumentNullException("claim");
		}
		return EncodeClaim(claim.ClaimType, claim.Value, claim.ValueType, claim.OriginalIssuer);
	}

	public static string EncodeClaim(string claimType, string claimValue, string claimValueType, string claimOriginalIssuer)
	{
		if (claimType == null)
		{
			throw new ArgumentNullException("claimType");
		}
		if (SPClaimTypes.Equals(SPClaimTypes.UserIdentifier, claimType))
		{
			throw new ArgumentException(null, "claimType");
		}
		if (SPClaimTypes.Equals("http://schemas.xmlsoap.org/ws/2005/05/identity/claims/name", claimType))
		{
			throw new ArgumentException(null, "claimType");
		}
		if (claimValue == null)
		{
			throw new ArgumentNullException("claimType");
		}
		if (claimValueType == null)
		{
			throw new ArgumentNullException("claimType");
		}
		if (claimOriginalIssuer == null)
		{
			throw new ArgumentNullException("claimType");
		}
		string text = null;
		if (SPClaimProviderManager.IsIdentityClaim(claimType, claimOriginalIssuer))
		{
			return ConvertClaimToMembership(claimType, claimValue, claimValueType, claimOriginalIssuer);
		}
		return ConvertClaimToRole(claimType, claimValue, claimValueType, claimOriginalIssuer);
	}

	public static SPClaim DecodeClaim(string value)
	{
		if (value == null)
		{
			throw new ArgumentNullException("value");
		}
		if (!IsEncodedClaim(value))
		{
			throw new ArgumentException(null, "value");
		}
		SPClaim sPClaim = null;
		string accountName = SPUtility.GetAccountName(value);
		return DecodeClaimFromFormsSuffix(accountName);
	}

	public static string EncodeClaimIntoFormsSuffix(string claimType, string claimValue, string claimValueType, string claimOriginalIssuer)
	{
		int num = -1;
		int num2 = -1;
		if (claimType == null)
		{
			throw new ArgumentNullException("claimType");
		}
		if (claimValue == null)
		{
			throw new ArgumentNullException("claimValue");
		}
		if (claimValueType == null)
		{
			throw new ArgumentNullException("claimValueType");
		}
		if (claimOriginalIssuer == null)
		{
			throw new ArgumentNullException("claimOriginalIssuer");
		}
		SPClaimEncodingManager local = Local;
		if (-1 == (num = local.ClaimsTypeEncodingObject.EncodeValue(claimType)))
		{
			throw new ArgumentException(null, "claimType");
		}
		if (-1 == (num2 = local.ClaimsValueTypeEncodingObject.EncodeValue(claimValueType)))
		{
			throw new ArgumentException(null, "claimValueType");
		}
		string text = null;
		int num3 = 48;
		char originalIssuerIndex = '0';
		string originalIssuerEncoded = null;
		EncodeOriginalIssuer(claimOriginalIssuer, out originalIssuerIndex, out originalIssuerEncoded);
		int maxLength = CalculateMaximumEncodedClaimValueSize(originalIssuerIndex, originalIssuerEncoded);
		string value = EncodeClaimValue(claimValue, maxLength);
		StringBuilder stringBuilder = new StringBuilder("");
		stringBuilder.Append((char)num3);
		stringBuilder.Append((char)num);
		stringBuilder.Append((char)num2);
		stringBuilder.Append(originalIssuerIndex);
		if (!string.IsNullOrEmpty(originalIssuerEncoded))
		{
			stringBuilder.Append('|');
			stringBuilder.Append(originalIssuerEncoded);
		}
		stringBuilder.Append('|');
		stringBuilder.Append(value);
		text = stringBuilder.ToString();
		return text.ToLowerInvariant();
	}

	public static bool TryToEncodeClaimIntoFormsSuffix(string claimType, string claimValue, string claimValueType, string claimOriginalIssuer, out string encodeClaimIntoFormsSuffix)
	{
		bool flag = false;
		encodeClaimIntoFormsSuffix = null;
		try
		{
			if (claimType == null)
			{
				return false;
			}
			if (claimValue == null)
			{
				return false;
			}
			if (claimValueType == null)
			{
				return false;
			}
			if (claimOriginalIssuer == null)
			{
				return false;
			}
			if (SPClaimTypes.Equals(SPClaimTypes.UserIdentifier, claimType) || SPClaimTypes.Equals("http://schemas.xmlsoap.org/ws/2005/05/identity/claims/name", claimType) || SPClaimTypes.Equals(SPClaimTypes.ProviderUserKey, claimType))
			{
				return false;
			}
			SPClaimEncodingManager local = Local;
			int num = local.ClaimsTypeEncodingObject.EncodeValue(claimType);
			int num2 = local.ClaimsValueTypeEncodingObject.EncodeValue(claimValueType);
			char originalIssuerIndex = '0';
			string originalIssuerEncoded = null;
			if (-1 == num || -1 == num2)
			{
				return false;
			}
			if (!TryEncodeOriginalIssuer(claimOriginalIssuer, out originalIssuerIndex, out originalIssuerEncoded))
			{
				return false;
			}
			int num3 = 48;
			int maxLength = CalculateMaximumEncodedClaimValueSize(originalIssuerIndex, originalIssuerEncoded);
			string encodedClaimValue = null;
			if (!TryEncodeClaimValue(claimValue, maxLength, out encodedClaimValue))
			{
				return false;
			}
			StringBuilder stringBuilder = new StringBuilder("");
			stringBuilder.Append((char)num3);
			stringBuilder.Append((char)num);
			stringBuilder.Append((char)num2);
			stringBuilder.Append(originalIssuerIndex);
			if (!string.IsNullOrEmpty(originalIssuerEncoded))
			{
				stringBuilder.Append('|');
				stringBuilder.Append(originalIssuerEncoded);
			}
			stringBuilder.Append('|');
			stringBuilder.Append(encodedClaimValue);
			encodeClaimIntoFormsSuffix = stringBuilder.ToString();
			encodeClaimIntoFormsSuffix = encodeClaimIntoFormsSuffix.ToLowerInvariant();
			return true;
		}
		catch (Exception)
		{
			return false;
		}
	}

	internal static bool IsFormsEncodedClaimSafeCharacter(char character)
	{
		bool flag = SPClaim.IsClaimXmlSafeCharacter(character);
		if (flag && (character == ':' || character == ',' || character == ';' || character == '|' || char.IsControl(character)))
		{
			flag = false;
		}
		return flag;
	}

	public static bool IsEncodedClaim(string value)
	{
		bool result = true;
		if (value == null)
		{
			throw new ArgumentNullException("value");
		}
		string providerName = SPUtility.GetProviderName(value);
		if (!string.Equals(providerName, "c", StringComparison.OrdinalIgnoreCase) && !string.Equals(providerName, "i", StringComparison.OrdinalIgnoreCase))
		{
			result = false;
		}
		else
		{
			string accountName = SPUtility.GetAccountName(value);
			if (string.IsNullOrEmpty(accountName))
			{
				result = false;
			}
		}
		return result;
	}

	internal static bool IsEncodedClaimUser(string value)
	{
		bool result = false;
		string providerName = SPUtility.GetProviderName(value);
		if (string.Equals(providerName, "i", StringComparison.OrdinalIgnoreCase))
		{
			result = true;
		}
		return result;
	}

	internal static bool IsEncodedClaimNonUser(string value)
	{
		bool flag = true;
		if (value == null)
		{
			return false;
		}
		string providerName = SPUtility.GetProviderName(value);
		if (!string.Equals(providerName, "c", StringComparison.OrdinalIgnoreCase))
		{
			return false;
		}
		string accountName = SPUtility.GetAccountName(value);
		if (string.IsNullOrEmpty(accountName))
		{
			return false;
		}
		return true;
	}

	public static SPClaim DecodeClaimFromFormsSuffix(string encodedValue)
	{
		if (encodedValue == null)
		{
			throw new ArgumentNullException("encodedValue");
		}
		if (encodedValue.Length < 6)
		{
			throw new ArgumentException(null, "encodedValue");
		}
		if (encodedValue[4] != '|')
		{
			throw new ArgumentException(null, "encodedValue");
		}
		string text = encodedValue.Substring(5);
		if (string.IsNullOrEmpty(text))
		{
			throw new ArgumentException(null, "encodedValue");
		}
		int num = text.IndexOf('|');
		string originalIssuerEncoded = null;
		string encodedValue2 = text;
		if (num != -1)
		{
			originalIssuerEncoded = text.Substring(0, num);
			encodedValue2 = text.Substring(num + 1);
		}
		else if (encodedValue[3] != 'w' && encodedValue[3] != 's')
		{
			throw new ArgumentException(null, "encodedValue");
		}
		SPClaimEncodingManager local = Local;
		string type = local.ClaimsTypeEncodingObject.DecodeValue(encodedValue[1]);
		string valueType = local.ClaimsValueTypeEncodingObject.DecodeValue(encodedValue[2]);
		string originalIssuer = DecodeOriginalIssuer(encodedValue[3], originalIssuerEncoded);
		string value = DecodeClaimValue(encodedValue2);
		return new SPClaim(type, value, valueType, originalIssuer);
	}

	public static string ConvertClaimToMembership(string claimType, string claimValue, string claimValueType, string claimOriginalIssuer)
	{
		string result = null;
		string text = EncodeClaimIntoFormsSuffix(claimType, claimValue, claimValueType, claimOriginalIssuer);
		if (text != null)
		{
			result = SPUtility.FormatAccountName("i", text);
		}
		return result;
	}

	public static string ConvertClaimToRole(string claimType, string claimValue, string claimValueType, string claimOriginalIssuer)
	{
		string result = null;
		string text = EncodeClaimIntoFormsSuffix(claimType, claimValue, claimValueType, claimOriginalIssuer);
		if (text != null)
		{
			result = SPUtility.FormatAccountName("c", text);
		}
		return result;
	}

	public static int CalculateMaximumEncodedClaimValueSize(char claimOriginalIssuerIndex, string claimOriginalIssuerEncoded)
	{
		int num = 2;
		if ('w' == claimOriginalIssuerIndex || 's' == claimOriginalIssuerIndex)
		{
			num = 1;
		}
		return 494 - num - claimOriginalIssuerEncoded.Length;
	}

	public void Refresh(SPClaimProviderManager claimProviderManager)
	{
		m_ClaimTypeEncoding.Refresh(claimProviderManager);
		m_ClaimValueTypeEncoding.Refresh(claimProviderManager);
		Update();
	}

	internal bool RefreshWithoutUpdate(SPClaimProviderManager claimProviderManager)
	{
		return m_ClaimTypeEncoding.Refresh(claimProviderManager) || m_ClaimValueTypeEncoding.Refresh(claimProviderManager);
	}

	internal bool Initialize()
	{
		return m_ClaimTypeEncoding.Initialize() || m_ClaimValueTypeEncoding.Initialize();
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	void IBackupRestore.AddBackupObjects(SPBackupRestoreObject parent)
	{
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPTypeName", SPResource.GetString("ClaimEncodingManagerTypeName"));
		sPBackupRestoreObject.Information.SetParameter("SPDescription", string.Empty);
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	bool IBackupRestore.OnAbort(object sender, SPBackupRestoreInformation args)
	{
		return true;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	bool IBackupRestore.OnPrepareBackup(object sender, SPBackupInformation args)
	{
		return true;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	bool IBackupRestore.OnBackup(object sender, SPBackupInformation args)
	{
		return true;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	bool IBackupRestore.OnBackupComplete(object sender, SPBackupInformation args)
	{
		return true;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	bool IBackupRestore.OnPreRestore(object sender, SPRestoreInformation args)
	{
		return true;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	bool IBackupRestore.OnRestore(object sender, SPRestoreInformation args)
	{
		args.CurrentProgress = 50;
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			throw new InvalidOperationException(SPResource.GetString("NoFarmObject"));
		}
		SPClaimEncodingManager sPClaimEncodingManager = args.Self.IBackupRestore as SPClaimEncodingManager;
		SPClaimEncodingManager local2 = Local;
		bool result = true;
		if (local2 == null)
		{
			args.Log(SPBackupRestoreLogSeverity.Verbose, SPResource.GetString("ClaimsBRClaimsEncodingManagerNotFound"));
			args.ChangePersistedObjectParentId(local.Id);
			sPClaimEncodingManager.Update();
		}
		else
		{
			args.Log(SPBackupRestoreLogSeverity.Verbose, SPResource.GetString("ClaimsBRClaimsEncodingManagerFoundAndOverwritten"));
			args.MergeSPPersistedObjectState(local2);
			local2.Update();
		}
		args.CurrentProgress = 100;
		return result;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	bool IBackupRestore.OnPostRestore(object sender, SPRestoreInformation args)
	{
		return true;
	}
}
