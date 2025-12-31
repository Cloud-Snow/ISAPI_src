using System;
using System.Runtime.Serialization;

namespace Microsoft.BusinessData.Infrastructure;

/// <summary>Represents the rights that the administrator or someone with the Manage Permissions right can set on a Business Data Catalog application and its metadata objects.</summary>
[Flags]
[Serializable]
public enum BdcRights : long
{
	/// <summary>No rights are specified.</summary>
	[EnumMember]
	None = 0L,
	/// <summary>Specifies rights for executing.</summary>
	[EnumMember]
	Execute = 1L,
	/// <summary>Specifies rights for editing.</summary>
	[EnumMember]
	Edit = 2L,
	/// <summary>Specifies rights to set permissions.</summary>
	[EnumMember]
	SetPermissions = 4L,
	/// <summary>Do not use. Reserved for future use.</summary>
	[EnumMember]
	UseInBusinessDataInLists = 8L,
	/// <summary>Specifies rights that can be selected in the client.</summary>
	[EnumMember]
	SelectableInClients = 0x10L
}
