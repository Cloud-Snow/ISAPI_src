using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Defines a query that is performed against the change log in Windows SharePoint Services.</summary>
[ClientCallableType(Name = "ChangeQuery", ServerTypeId = "{887a7218-1232-4cfc-b78f-88d54e9d8ec7}", ValueObject = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPChangeQuery
{
	internal int m_objectTypeMask;

	internal int m_changeTypeMaskSQL;

	private SPChangeToken m_changeTokenStart;

	private SPChangeToken m_changeTokenEnd;

	private long m_fetchLimit = 1000L;

	private int m_itemId;

	private string m_pathLike;

	private bool m_bLatestFirst;

	private bool m_bRecursiveAll;

	private bool m_ignoreStartTokenNotFoundError;

	internal bool IncludeInternalSecurityPolicyChanges { get; set; }

	[ClientCallable]
	public long FetchLimit
	{
		get
		{
			return m_fetchLimit;
		}
		set
		{
			if (value < 0 || value > 2000)
			{
				throw SPUtility.GetStandardArgumentException("FetchLimit");
			}
			m_fetchLimit = value;
		}
	}

	internal int ItemId
	{
		get
		{
			return m_itemId;
		}
		set
		{
			if (value < 0)
			{
				throw SPUtility.GetStandardArgumentException("ItemId");
			}
			m_itemId = value;
		}
	}

	internal string PathLike
	{
		get
		{
			return m_pathLike;
		}
		set
		{
			m_pathLike = value;
		}
	}

	internal bool SuppressSecurityTrimming { get; set; }

	[ClientCallable]
	public bool LatestFirst
	{
		get
		{
			return m_bLatestFirst;
		}
		set
		{
			m_bLatestFirst = value;
		}
	}

	internal bool RecursiveAll
	{
		get
		{
			return m_bRecursiveAll;
		}
		set
		{
			m_bRecursiveAll = value;
		}
	}

	/// <summary>Gets or sets a token that specifies the start date and time for changes that are returned through the query.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that specifies a starting date and time. An <see cref="T:Microsoft.SharePoint.SPException" /> exception is thrown if the token refers to a time before the start of the current change log. To start at the beginning of the change log, set the SPChangeTokenStart property to a null value.</returns>
	[ClientCallable]
	public SPChangeToken ChangeTokenStart
	{
		get
		{
			return m_changeTokenStart;
		}
		set
		{
			m_changeTokenStart = value;
		}
	}

	/// <summary>Gets or sets a token that specifies the end date and time that changes can be returned through the query.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that specifies an ending date and time.</returns>
	[ClientCallable]
	public SPChangeToken ChangeTokenEnd
	{
		get
		{
			return m_changeTokenEnd;
		}
		set
		{
			m_changeTokenEnd = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes to <see cref="T:Microsoft.SharePoint.SPListItem" /> objects are included in the query.</summary>
	/// <returns>true to include changes to list items; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool Item
	{
		get
		{
			return (m_objectTypeMask & 1) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 1;
			}
			else
			{
				m_objectTypeMask &= -2;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes to lists are included in the query.</summary>
	/// <returns>true to include changes to lists; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool List
	{
		get
		{
			return (m_objectTypeMask & 2) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 2;
			}
			else
			{
				m_objectTypeMask &= -3;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes to <see cref="T:Microsoft.SharePoint.SPWeb" /> objects are included in the query.</summary>
	/// <returns>true to include changes to SPWeb objects; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool Web
	{
		get
		{
			return (m_objectTypeMask & 4) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 4;
			}
			else
			{
				m_objectTypeMask &= -5;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes to <see cref="T:Microsoft.SharePoint.SPSite" /> objects are included in the query.</summary>
	/// <returns>true to include changes to SPSite objects; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool Site
	{
		get
		{
			return (m_objectTypeMask & 8) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 8;
			}
			else
			{
				m_objectTypeMask &= -9;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes to <see cref="T:Microsoft.SharePoint.SPFile" /> objects are included in the query.</summary>
	/// <returns>true to include changes to files; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool File
	{
		get
		{
			return (m_objectTypeMask & 0x10) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 16;
			}
			else
			{
				m_objectTypeMask &= -17;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes to <see cref="T:Microsoft.SharePoint.SPFolder" /> objects are included in the query.</summary>
	/// <returns>true to include changes to folders; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool Folder
	{
		get
		{
			return (m_objectTypeMask & 0x20) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 32;
			}
			else
			{
				m_objectTypeMask &= -33;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes to <see cref="T:Microsoft.SharePoint.SPAlert" /> objects are included in the query.</summary>
	/// <returns>true to include changes to alerts; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool Alert
	{
		get
		{
			return (m_objectTypeMask & 0x40) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 64;
			}
			else
			{
				m_objectTypeMask &= -65;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes to <see cref="T:Microsoft.SharePoint.SPUser" /> objects are included in the query.</summary>
	/// <returns>true to include changes to users; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool User
	{
		get
		{
			return (m_objectTypeMask & 0x80) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 128;
			}
			else
			{
				m_objectTypeMask &= -129;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes to <see cref="T:Microsoft.SharePoint.SPGroup" /> objects are included in the query.</summary>
	/// <returns>true to include changes to groups; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool Group
	{
		get
		{
			return (m_objectTypeMask & 0x100) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 256;
			}
			else
			{
				m_objectTypeMask &= -257;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes to <see cref="T:Microsoft.SharePoint.SPContentType" /> objects are included in the query.</summary>
	/// <returns>true to include changes to content types; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool ContentType
	{
		get
		{
			return (m_objectTypeMask & 0x200) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 512;
			}
			else
			{
				m_objectTypeMask &= -513;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes to <see cref="T:Microsoft.SharePoint.SPField" /> objects are included in the query.</summary>
	/// <returns>true to include changes to fields; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool Field
	{
		get
		{
			return (m_objectTypeMask & 0x400) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 1024;
			}
			else
			{
				m_objectTypeMask &= -1025;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether modifications to security policies are included in the query.</summary>
	/// <returns>true to include modifications to security policies; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool SecurityPolicy
	{
		get
		{
			return (m_objectTypeMask & 0x800) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 2048;
			}
			else
			{
				m_objectTypeMask &= -2049;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes to <see cref="T:Microsoft.SharePoint.SPView" /> objects are included in the query.</summary>
	/// <returns>true to include changes to SPView objects; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool View
	{
		get
		{
			return (m_objectTypeMask & 0x1000) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 4096;
			}
			else
			{
				m_objectTypeMask &= -4097;
			}
		}
	}

	internal bool FileFragment
	{
		get
		{
			return (m_objectTypeMask & 0x2000) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 8192;
			}
			else
			{
				m_objectTypeMask &= -8193;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes that add objects are included in the query.</summary>
	/// <returns>true to include changes that add objects; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool Add
	{
		get
		{
			return (m_changeTypeMaskSQL & 0x1000) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMaskSQL |= 4096;
			}
			else
			{
				m_changeTypeMaskSQL &= -4097;
			}
		}
	}

	internal bool ListContentTypeAdd
	{
		get
		{
			return ChangeTypeExistsInMask(SPChangeCollection.SPChangeTypeSQL.ListContentTypeAdd);
		}
		set
		{
			SetChangeTypeInMask(SPChangeCollection.SPChangeTypeSQL.ListContentTypeAdd, value);
		}
	}

	internal bool ListContentTypeDelete
	{
		get
		{
			return ChangeTypeExistsInMask(SPChangeCollection.SPChangeTypeSQL.ListContentTypeDelete);
		}
		set
		{
			SetChangeTypeInMask(SPChangeCollection.SPChangeTypeSQL.ListContentTypeDelete, value);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether object updates are included in the query.</summary>
	/// <returns>true to include updates to objects; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool Update
	{
		get
		{
			return (m_changeTypeMaskSQL & 0x2000) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMaskSQL |= 8192;
			}
			else
			{
				m_changeTypeMaskSQL &= -8193;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes that delete objects are included in the query.</summary>
	/// <returns>true to include deletions; otherwise, false. The default is false.</returns>
	[ClientCallable(Name = "DeleteObject")]
	public bool Delete
	{
		get
		{
			return (m_changeTypeMaskSQL & 0x4000) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMaskSQL |= 16384;
			}
			else
			{
				m_changeTypeMaskSQL &= -16385;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes that rename objects are included in the query.</summary>
	/// <returns>true to include renaming changes; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool Rename
	{
		get
		{
			return (m_changeTypeMaskSQL & 0x8000) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMaskSQL |= 32768;
			}
			else
			{
				m_changeTypeMaskSQL &= -32769;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes that move objects are included in the query.</summary>
	/// <returns>true to include move changes; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool Move
	{
		get
		{
			return (m_changeTypeMaskSQL & 0x4010000) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMaskSQL |= 67174400;
			}
			else
			{
				m_changeTypeMaskSQL &= -67174401;
			}
		}
	}

	internal bool MoveInto
	{
		get
		{
			return ChangeTypeExistsInMask(SPChangeCollection.SPChangeTypeSQL.MoveInto);
		}
		set
		{
			SetChangeTypeInMask(SPChangeCollection.SPChangeTypeSQL.MoveInto, value);
		}
	}

	internal bool MoveAway
	{
		get
		{
			return ChangeTypeExistsInMask(SPChangeCollection.SPChangeTypeSQL.MoveAway);
		}
		set
		{
			SetChangeTypeInMask(SPChangeCollection.SPChangeTypeSQL.MoveAway, value);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes that restore items from the Recycle Bin or from a backup are included in the query.</summary>
	/// <returns>true to include changes that restore items; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool Restore
	{
		get
		{
			return (m_changeTypeMaskSQL & 0x20000) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMaskSQL |= 131072;
			}
			else
			{
				m_changeTypeMaskSQL &= -131073;
			}
		}
	}

	internal bool ScopeAdd
	{
		get
		{
			return ChangeTypeExistsInMask(SPChangeCollection.SPChangeTypeSQL.ScopeAdd);
		}
		set
		{
			SetChangeTypeInMask(SPChangeCollection.SPChangeTypeSQL.ScopeAdd, value);
		}
	}

	internal bool ScopeDelete
	{
		get
		{
			return ChangeTypeExistsInMask(SPChangeCollection.SPChangeTypeSQL.ScopeDelete);
		}
		set
		{
			SetChangeTypeInMask(SPChangeCollection.SPChangeTypeSQL.ScopeDelete, value);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes that add role definitions are included in the query.</summary>
	/// <returns>true to include changes that add role definitions; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool RoleDefinitionAdd
	{
		get
		{
			return (m_changeTypeMaskSQL & 0x40000) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMaskSQL |= 262144;
			}
			else
			{
				m_changeTypeMaskSQL &= -262145;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes that delete role definitions are included in the query.</summary>
	/// <returns>true to include changes that delete role definitions; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool RoleDefinitionDelete
	{
		get
		{
			return (m_changeTypeMaskSQL & 0x800000) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMaskSQL |= 8388608;
			}
			else
			{
				m_changeTypeMaskSQL &= -8388609;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes that modify role definitions are included in the query.</summary>
	/// <returns>true to include changes that modify role definitions; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool RoleDefinitionUpdate
	{
		get
		{
			return (m_changeTypeMaskSQL & 0x1000000) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMaskSQL |= 16777216;
			}
			else
			{
				m_changeTypeMaskSQL &= -16777217;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes that add role assignments are included in the query.</summary>
	/// <returns>true to include changes that add role assignments; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool RoleAssignmentAdd
	{
		get
		{
			return (m_changeTypeMaskSQL & 0x80000) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMaskSQL |= 524288;
			}
			else
			{
				m_changeTypeMaskSQL &= -524289;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes that delete role assignments are included in the query.</summary>
	/// <returns>true to include changes that delete role assignments; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool RoleAssignmentDelete
	{
		get
		{
			return (m_changeTypeMaskSQL & 0x2000000) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMaskSQL |= 33554432;
			}
			else
			{
				m_changeTypeMaskSQL &= -33554433;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes that add users to groups are included in the query.</summary>
	/// <returns>true to include changes that add users to groups; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool GroupMembershipAdd
	{
		get
		{
			return (m_changeTypeMaskSQL & 0x200000) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMaskSQL |= 2097152;
			}
			else
			{
				m_changeTypeMaskSQL &= -2097153;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether changes that delete users from groups are included in the change query.</summary>
	/// <returns>true to include deletions from groups; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool GroupMembershipDelete
	{
		get
		{
			return (m_changeTypeMaskSQL & 0x400000) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMaskSQL |= 4194304;
			}
			else
			{
				m_changeTypeMaskSQL &= -4194305;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether system modifications to objects are included in the query.</summary>
	/// <returns>true to include system updates; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool SystemUpdate
	{
		get
		{
			return (m_changeTypeMaskSQL & 0x100000) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMaskSQL |= 1048576;
			}
			else
			{
				m_changeTypeMaskSQL &= -1048577;
			}
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal bool Dirty
	{
		get
		{
			return (m_changeTypeMaskSQL & 0x40000000) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMaskSQL |= 1073741824;
			}
			else
			{
				m_changeTypeMaskSQL &= -1073741825;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether navigation changes are included in the query.</summary>
	/// <returns>true to include navigation changes; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool Navigation
	{
		get
		{
			return (m_changeTypeMaskSQL & 0x8000000) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMaskSQL |= 134217728;
			}
			else
			{
				m_changeTypeMaskSQL &= -134217729;
			}
		}
	}

	internal bool IgnoreStartTokenNotFoundError
	{
		get
		{
			return m_ignoreStartTokenNotFoundError;
		}
		set
		{
			m_ignoreStartTokenNotFoundError = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPChangeQuery" /> class.</summary>
	/// <param name="AllChangeObjectTypes">true to return all object types in the change query; otherwise, false. If false, changes are returned only for object types that have an SPChangeQuery object type property that is set to true.</param>
	/// <param name="AllChangeTypes">true to return all types of changes in the query; otherwise, false. If false, changes are returned only for change types that have an SPChangeQuery property that is set to true. </param>
	public SPChangeQuery(bool AllChangeObjectTypes, bool AllChangeTypes)
	{
		if (AllChangeObjectTypes)
		{
			m_objectTypeMask = 65535;
		}
		else
		{
			m_objectTypeMask = 0;
		}
		if (AllChangeTypes)
		{
			m_changeTypeMaskSQL = -4096;
		}
		else
		{
			m_changeTypeMaskSQL = 0;
		}
		m_changeTokenStart = null;
		m_changeTokenEnd = null;
	}

	internal SPChangeQuery()
		: this(AllChangeObjectTypes: false, AllChangeTypes: false)
	{
	}

	private bool ChangeTypeExistsInMask(SPChangeCollection.SPChangeTypeSQL type)
	{
		return ((uint)m_changeTypeMaskSQL & (uint)type) != 0;
	}

	private void SetChangeTypeInMask(SPChangeCollection.SPChangeTypeSQL type, bool value)
	{
		if (value)
		{
			m_changeTypeMaskSQL |= (int)type;
		}
		else
		{
			m_changeTypeMaskSQL &= (int)(~type);
		}
	}

	internal void TurnOffAllSecurityChanges()
	{
		GroupMembershipAdd = false;
		GroupMembershipDelete = false;
		RoleAssignmentAdd = false;
		RoleAssignmentDelete = false;
		RoleDefinitionAdd = false;
		RoleDefinitionDelete = false;
		RoleDefinitionUpdate = false;
		ScopeAdd = false;
		ScopeDelete = false;
		SecurityPolicy = false;
		Group = false;
		User = false;
		IncludeInternalSecurityPolicyChanges = false;
	}
}
