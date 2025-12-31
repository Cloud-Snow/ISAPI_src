using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.SocialData;

[DataContract(Name = "D", Namespace = "http://Microsoft/Office/Server/SocialData")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class SecTrimAccessCacheData
{
	[DataContract(Name = "TTL", Namespace = "http://Microsoft/Office/Server/SocialData")]
	[Flags]
	internal enum AccessTTLType
	{
		[EnumMember]
		UnInitialized = 0,
		[EnumMember]
		Short = 1,
		[EnumMember]
		Medium = 2,
		[EnumMember]
		Long = 4
	}

	[DataContract(Name = "AST", Namespace = "http://Microsoft/Office/Server/SocialData")]
	[Flags]
	internal enum AccessStateType
	{
		[EnumMember]
		UnInitialized = 0,
		[EnumMember]
		Access = 1,
		[EnumMember]
		NoAccess = 2,
		[EnumMember]
		Indeterminate = 4
	}

	[DataContract(Name = "AAT", Namespace = "http://Microsoft/Office/Server/SocialData")]
	[Flags]
	internal enum AccessAuthorityType
	{
		UnInitialized = 0,
		SecTrimProvider = 1,
		External = 2
	}

	private AccessStateType m_AccessState;

	private AccessTTLType m_AccessTTL;

	private AccessAuthorityType m_AccessAuthority;

	internal AccessStateType AccessState
	{
		get
		{
			return m_AccessState;
		}
		set
		{
			m_AccessState = value;
		}
	}

	internal AccessAuthorityType AccessAuthority
	{
		get
		{
			return m_AccessAuthority;
		}
		set
		{
			m_AccessAuthority = value;
		}
	}

	internal AccessTTLType AccessTTL
	{
		get
		{
			return m_AccessTTL;
		}
		set
		{
			m_AccessTTL = value;
		}
	}

	[DataMember(Name = "U", EmitDefaultValue = false, Order = 1)]
	internal string Url { get; set; }

	[DataMember(Name = "A", EmitDefaultValue = false)]
	internal int intAuthority
	{
		get
		{
			return (int)m_AccessAuthority;
		}
		set
		{
			m_AccessAuthority = (AccessAuthorityType)value;
		}
	}

	[DataMember(Name = "S", EmitDefaultValue = false)]
	internal int intAccessState
	{
		get
		{
			return (int)m_AccessState;
		}
		set
		{
			m_AccessState = (AccessStateType)value;
		}
	}

	[DataMember(Name = "L", EmitDefaultValue = false)]
	internal int intAccessTTL
	{
		get
		{
			return (int)m_AccessTTL;
		}
		set
		{
			m_AccessTTL = (AccessTTLType)value;
		}
	}

	[DataMember(Name = "C")]
	internal int BackoffCnt { get; set; }

	[DataMember(Name = "T", EmitDefaultValue = false)]
	internal DateTime LastUpdateTime { get; set; }

	internal SecTrimAccessCacheData()
	{
		Url = null;
		AccessAuthority = AccessAuthorityType.UnInitialized;
		AccessState = AccessStateType.UnInitialized;
		AccessTTL = AccessTTLType.UnInitialized;
		BackoffCnt = 0;
		LastUpdateTime = DateTime.UtcNow;
	}

	internal SecTrimAccessCacheData(SecTrimAccessCacheData secTrimSecTrimAccessCacheData)
	{
		Url = secTrimSecTrimAccessCacheData.Url;
		AccessAuthority = secTrimSecTrimAccessCacheData.AccessAuthority;
		AccessState = secTrimSecTrimAccessCacheData.AccessState;
		AccessTTL = secTrimSecTrimAccessCacheData.AccessTTL;
		BackoffCnt = 0;
		LastUpdateTime = DateTime.UtcNow;
	}
}
