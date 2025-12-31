using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.BusinessData.SystemSpecific;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.SharedService;

[DataContract(Name = "SafetyNetStruct", Namespace = "Microsoft.SharePoint.BusinessData")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SafetyNetStruct
{
	[DataMember]
	private ThrottleScope throttleScope;

	[DataMember]
	private ThrottleType throttleType;

	[DataMember]
	private int maxLimit;

	[DataMember]
	private int defaultLimit;

	[DataMember]
	private bool enabled;

	[DataMember]
	private Guid proxyId;

	public ThrottleScope ThrottleScope
	{
		get
		{
			return throttleScope;
		}
		set
		{
			throttleScope = value;
		}
	}

	public ThrottleType ThrottleType
	{
		get
		{
			return throttleType;
		}
		set
		{
			throttleType = value;
		}
	}

	public int MaxLimit
	{
		get
		{
			return maxLimit;
		}
		set
		{
			maxLimit = value;
		}
	}

	public int DefaultLimit
	{
		get
		{
			return defaultLimit;
		}
		set
		{
			defaultLimit = value;
		}
	}

	public bool Enabled
	{
		get
		{
			return enabled;
		}
		set
		{
			enabled = value;
		}
	}

	public Guid ProxyId => proxyId;

	public SafetyNetStruct(ThrottleScope throttleScope, ThrottleType throttleType, int maxLimit, int defaultLimit, bool enabled, Guid proxyId)
	{
		this.throttleScope = throttleScope;
		this.throttleType = throttleType;
		this.maxLimit = maxLimit;
		this.defaultLimit = defaultLimit;
		this.enabled = enabled;
		this.proxyId = proxyId;
	}

	public override bool Equals(object obj)
	{
		if (!(obj is SafetyNetStruct safetyNetStruct))
		{
			return false;
		}
		if (DefaultLimit == safetyNetStruct.DefaultLimit && ProxyId == safetyNetStruct.ProxyId && MaxLimit == safetyNetStruct.MaxLimit && Enabled == safetyNetStruct.Enabled && ThrottleScope == safetyNetStruct.ThrottleScope)
		{
			return ThrottleType == safetyNetStruct.ThrottleType;
		}
		return false;
	}

	public override int GetHashCode()
	{
		return DefaultLimit.GetHashCode() ^ ProxyId.GetHashCode() ^ MaxLimit.GetHashCode() ^ Enabled.GetHashCode() ^ ThrottleScope.GetHashCode() ^ ThrottleType.GetHashCode();
	}
}
