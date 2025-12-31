using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a change that has been made to objects or metadata within an item, list, Web site, or site collection scope, or a security policy change at the Web application scope that has  been recorded in the Windows SharePoint Services change log.</summary>
[ClientCallableType(Name = "Change", ServerTypeId = "{c717121b-f82f-4afb-a2b7-25f67522120f}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType(ForcePolymorphicForReturnTypes = true)]
public class SPChange
{
	private SPChangeCollection m_changes;

	internal object[] m_row;

	internal SPChangeCollection Changes => m_changes;

	/// <summary>Gets the type of change that has been made to the item.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeType" /> value that indicates the type of change, including adding, updating, deleting, or renaming changes, but also moving items away from or into lists and folders. The value Rename applies to a change in the object’s URL at the leaf node. The values MovedAway and MovedInto apply to a change in one of the branch nodes of the URL. In order to correctly record moves, the change log records the following:Moving from or to a folder:MovedAway event on the source list.MovedInto event on the destination list.Moving from or to a site:MovedAway event on the source Web site.MovedInto event on the destination site.At the <see cref="T:Microsoft.SharePoint.SPSite" /> and <see cref="T:Microsoft.SharePoint.Administration.SPContentDatabase" /> scopes, only the MovedAway event is recorded.</returns>
	[ClientCallable]
	public SPChangeType ChangeType => (SPChangeCollection.SPChangeTypeSQL)((int)m_row[11] & -4096) switch
	{
		SPChangeCollection.SPChangeTypeSQL.Add => SPChangeType.Add, 
		SPChangeCollection.SPChangeTypeSQL.Modify => SPChangeType.Update, 
		SPChangeCollection.SPChangeTypeSQL.Delete => SPChangeType.Delete, 
		SPChangeCollection.SPChangeTypeSQL.Rename => SPChangeType.Rename, 
		SPChangeCollection.SPChangeTypeSQL.MoveAway => SPChangeType.MoveAway, 
		SPChangeCollection.SPChangeTypeSQL.MoveInto => SPChangeType.MoveInto, 
		SPChangeCollection.SPChangeTypeSQL.Restore => SPChangeType.Restore, 
		SPChangeCollection.SPChangeTypeSQL.RoleAdd => SPChangeType.RoleAdd, 
		SPChangeCollection.SPChangeTypeSQL.RoleDelete => SPChangeType.RoleDelete, 
		SPChangeCollection.SPChangeTypeSQL.RoleUpdate => SPChangeType.RoleUpdate, 
		SPChangeCollection.SPChangeTypeSQL.AssignmentAdd => SPChangeType.AssignmentAdd, 
		SPChangeCollection.SPChangeTypeSQL.AssignmentDelete => SPChangeType.AssignmentDelete, 
		SPChangeCollection.SPChangeTypeSQL.MemberAdd => SPChangeType.MemberAdd, 
		SPChangeCollection.SPChangeTypeSQL.MemberDelete => SPChangeType.MemberDelete, 
		SPChangeCollection.SPChangeTypeSQL.SystemModify => SPChangeType.SystemUpdate, 
		SPChangeCollection.SPChangeTypeSQL.Navigation => SPChangeType.Navigation, 
		SPChangeCollection.SPChangeTypeSQL.ScopeAdd => SPChangeType.ScopeAdd, 
		SPChangeCollection.SPChangeTypeSQL.ScopeDelete => SPChangeType.ScopeDelete, 
		SPChangeCollection.SPChangeTypeSQL.ListContentTypeAdd => SPChangeType.ListContentTypeAdd, 
		SPChangeCollection.SPChangeTypeSQL.ListContentTypeDelete => SPChangeType.ListContentTypeDelete, 
		SPChangeCollection.SPChangeTypeSQL.Dirty => SPChangeType.Dirty, 
		_ => throw new NotSupportedException(), 
	};

	/// <summary>Gets the site ID of the site collection in which the object changed.</summary>
	/// <returns>A GUID that represents the site ID.</returns>
	[ClientCallable]
	public Guid SiteId => (Guid)m_row[2];

	/// <summary>Gets the time at which the change was committed to the change log.</summary>
	/// <returns>A DateTime structure that indicates when the change was committed.</returns>
	[ClientCallable]
	public DateTime Time => DateTime.SpecifyKind((DateTime)m_row[13], DateTimeKind.Utc);

	/// <summary>Gets the unique change token of the object that has changed.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that represents the change token.</returns>
	[ClientCallable]
	public SPChangeToken ChangeToken => new SPChangeToken(this);

	internal long ChangeNumber => (long)m_row[1];

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedProperty)]
	protected Guid InternalWebId
	{
		get
		{
			object obj = m_row[3];
			if (obj is DBNull)
			{
				throw new NotSupportedException();
			}
			return (Guid)obj;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedProperty)]
	protected Guid InternalListId
	{
		get
		{
			object obj = m_row[4];
			if (obj is DBNull)
			{
				throw new NotSupportedException();
			}
			return (Guid)obj;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedProperty)]
	protected Guid InternalUniqueId
	{
		get
		{
			object obj = m_row[6];
			if (obj is DBNull)
			{
				throw new NotSupportedException();
			}
			return (Guid)obj;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedProperty)]
	protected string InternalUrl
	{
		get
		{
			object obj = m_row[10];
			if (obj is DBNull)
			{
				throw new NotSupportedException();
			}
			return (string)obj;
		}
	}

	internal string ModifiedBy
	{
		get
		{
			if ((long)m_row.Length <= 18L)
			{
				return null;
			}
			object obj = m_row[18];
			if (obj is DBNull)
			{
				return null;
			}
			return (string)obj;
		}
	}

	internal Guid? DocClientId
	{
		get
		{
			if (!TryGetClientId(out var g))
			{
				return null;
			}
			return g;
		}
	}

	internal Guid? CorrelationId
	{
		get
		{
			if ((long)m_row.Length <= 19L)
			{
				return null;
			}
			object obj = m_row[19];
			if (obj is DBNull)
			{
				return null;
			}
			return (Guid)obj;
		}
	}

	internal Guid OriginatorId
	{
		get
		{
			if ((long)m_row.Length <= 21L)
			{
				return Guid.Empty;
			}
			object obj = m_row[21];
			if (!(obj is DBNull))
			{
				return (Guid)obj;
			}
			return Guid.Empty;
		}
	}

	internal SPChange(SPChangeCollection changes, object[] row)
	{
		m_changes = changes;
		m_row = row;
	}

	internal SPChange(SPChangeCollection changes, ArrayList rows, int rowIndex)
	{
		m_changes = changes;
		m_row = (object[])rows[rowIndex];
	}

	internal bool TryGetClientId(out Guid g)
	{
		g = Guid.Empty;
		if (m_row[15] == null || m_row[15] is DBNull)
		{
			return false;
		}
		byte[] array = (byte[])m_row[15];
		if (array == null || array.Length == 0)
		{
			return false;
		}
		try
		{
			g = new Guid(array);
			return true;
		}
		catch (ArgumentNullException)
		{
			return false;
		}
		catch (ArgumentException)
		{
			return false;
		}
	}
}
