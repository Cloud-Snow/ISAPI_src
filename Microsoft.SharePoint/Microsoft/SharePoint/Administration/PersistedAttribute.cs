using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Indicates that this property should be stored in the configuration database.</summary>
[AttributeUsage(AttributeTargets.Field)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PersistedAttribute : Attribute
{
	private PersistedAttributeMergeType m_MergeType;

	private PersistedAttributeDemoteType m_DemoteType;

	public PersistedAttributeMergeType MergeType => m_MergeType;

	internal PersistedAttributeDemoteType DemoteType => m_DemoteType;

	/// <summary>When used on fields of a subclass of the <see cref="T:Microsoft.SharePoint.Administration.SPAutoSerializingObject" /> class, initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.PersistedAttribute" /> class. </summary>
	public PersistedAttribute()
	{
	}

	public PersistedAttribute(PersistedAttributeMergeType MergeType)
	{
		m_MergeType = MergeType;
	}

	internal PersistedAttribute(PersistedAttributeDemoteType demoteType)
	{
		m_DemoteType = demoteType;
	}
}
