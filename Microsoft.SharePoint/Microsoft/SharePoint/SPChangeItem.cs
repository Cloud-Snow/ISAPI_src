using System;
using System.Collections;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents a change to an item.</summary>
[ClientCallableType(Name = "ChangeItem", ServerTypeId = "{3e4716ac-a622-4d48-bc14-3fecabd52e21}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPChangeItem : SPChange
{
	internal class SPChangeChildInfo
	{
		public SPFileSystemObjectType DocsType { get; set; }

		public Guid ParentDocId { get; set; }

		public Guid DocId { get; set; }

		public int? ETagVersion { get; set; }

		public string ProgId { get; set; }

		public SPChangeItem ParentChange { get; set; }

		public string ETag
		{
			get
			{
				switch (DocsType)
				{
				case SPFileSystemObjectType.File:
					return SPFile.BuildETag(DocId, ETagVersion.Value, ETagFlags.fetNone);
				case SPFileSystemObjectType.Folder:
					if (ETagVersion.HasValue)
					{
						return SPFolder.BuildETag(DocId, ETagVersion.Value);
					}
					return null;
				default:
					throw new NotSupportedException();
				}
			}
		}

		public Guid OriginatorId => ParentChange.OriginatorId;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.DebugOnly)]
	internal string ETag
	{
		get
		{
			switch (DocsType)
			{
			case SPFileSystemObjectType.File:
				if (ETagVersion.HasValue)
				{
					return SPFile.BuildETag(UniqueId, ETagVersion.Value, ETagFlags.fetNone);
				}
				return null;
			case SPFileSystemObjectType.Folder:
				if (ETagVersion.HasValue)
				{
					return SPFolder.BuildETag(UniqueId, ETagVersion.Value);
				}
				return null;
			default:
				return null;
			}
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.DebugOnly)]
	internal SPFileSystemObjectType DocsType
	{
		get
		{
			object obj = m_row[17];
			if (obj is DBNull)
			{
				return SPFileSystemObjectType.Invalid;
			}
			return (SPFileSystemObjectType)(byte)obj;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.DebugOnly)]
	internal Guid? ParentDocId
	{
		get
		{
			object obj = m_row[16];
			if (obj is DBNull)
			{
				return null;
			}
			return (Guid?)obj;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.DebugOnly)]
	internal int? ETagVersion
	{
		get
		{
			object obj = m_row[14];
			if (obj is DBNull)
			{
				return null;
			}
			return (int?)obj;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.DebugOnly)]
	internal string ProgId
	{
		get
		{
			if ((long)m_row.Length <= 20L)
			{
				return string.Empty;
			}
			object obj = m_row[20];
			if (obj is DBNull)
			{
				return string.Empty;
			}
			return (string)obj;
		}
	}

	/// <summary>Gets the GUID of the site containing the item that has changed.</summary>
	/// <returns>A GUID that identifies the site.</returns>
	[ClientCallable]
	public Guid WebId
	{
		[ClientCallableExceptionConstraint(FixedId = "a", ErrorType = typeof(NotSupportedException), Condition = "Thrown if the WebId in the SPChangeCollection's ChangeFields is null.")]
		get
		{
			return base.InternalWebId;
		}
	}

	[ClientCallable]
	internal string Editor
	{
		get
		{
			if (base.Changes.RequireSecurityTrim)
			{
				return base.ModifiedBy;
			}
			return string.Empty;
		}
	}

	[ClientCallable]
	internal string ServerRelativeUrl
	{
		get
		{
			if (base.Changes.RequireSecurityTrim)
			{
				return "/" + base.InternalUrl;
			}
			return string.Empty;
		}
	}

	/// <summary>Gets the GUID of the list containing the item that has changed.</summary>
	/// <returns>A GUID that identifies the list.</returns>
	[ClientCallable]
	public Guid ListId
	{
		[ClientCallableExceptionConstraint(FixedId = "a", ErrorType = typeof(NotSupportedException), Condition = "Thrown if the ListId in the SPChangeCollection's ChangeFields is null.")]
		get
		{
			return base.InternalListId;
		}
	}

	/// <summary>Gets the GUID of the item that has changed.</summary>
	/// <returns>A GUID that identifies the item that has changed.</returns>
	public Guid UniqueId => base.InternalUniqueId;

	/// <summary>Gets the GUID of the list that contains the item before a change that involves URL renaming.</summary>
	/// <returns>A GUID that identifies the list before the change.</returns>
	public Guid BeforeListId
	{
		get
		{
			SPChangeCollection.SPChangeTypeSQL sPChangeTypeSQL = (SPChangeCollection.SPChangeTypeSQL)((int)m_row[11] & -4096);
			object obj = ((sPChangeTypeSQL != SPChangeCollection.SPChangeTypeSQL.MoveInto) ? m_row[4] : m_row[7]);
			if (obj is DBNull)
			{
				throw new NotSupportedException();
			}
			return (Guid)obj;
		}
	}

	/// <summary>Gets the GUID of the list that contains the item after a change that involves URL renaming. </summary>
	/// <returns>A GUID that identifies the list following the change.</returns>
	public Guid AfterListId
	{
		get
		{
			SPChangeCollection.SPChangeTypeSQL sPChangeTypeSQL = (SPChangeCollection.SPChangeTypeSQL)((int)m_row[11] & -4096);
			object obj = ((sPChangeTypeSQL != SPChangeCollection.SPChangeTypeSQL.MoveAway) ? m_row[4] : m_row[7]);
			if (obj is DBNull)
			{
				throw new NotSupportedException();
			}
			return (Guid)obj;
		}
	}

	/// <summary>Gets the integer that identifies the item that has changed. </summary>
	/// <returns>A 32-bit integer that identifies the item.</returns>
	[ClientCallable(Name = "ItemId")]
	public int Id
	{
		[ClientCallableExceptionConstraint(FixedId = "a", ErrorType = typeof(NotSupportedException), Condition = "Thrown if the ItemId in the SPChangeCollection's ChangeFields is null.")]
		get
		{
			object obj = m_row[5];
			if (obj is DBNull)
			{
				throw new NotSupportedException();
			}
			return (int)obj;
		}
	}

	/// <summary>Gets an integer that identifies the item before a change that involves URL renaming.</summary>
	/// <returns>A 32-bit integer that identifies the item before the change.</returns>
	public int BeforeId
	{
		get
		{
			SPChangeCollection.SPChangeTypeSQL sPChangeTypeSQL = (SPChangeCollection.SPChangeTypeSQL)((int)m_row[11] & -4096);
			object obj = ((sPChangeTypeSQL != SPChangeCollection.SPChangeTypeSQL.MoveInto) ? m_row[5] : m_row[8]);
			if (obj is DBNull)
			{
				throw new NotSupportedException();
			}
			return (int)obj;
		}
	}

	/// <summary>Gets an integer that identifies the item after a change that involves URL renaming.</summary>
	/// <returns>A 32-bit integer that identifies the item following the change.</returns>
	public int AfterId
	{
		get
		{
			SPChangeCollection.SPChangeTypeSQL sPChangeTypeSQL = (SPChangeCollection.SPChangeTypeSQL)((int)m_row[11] & -4096);
			object obj = ((sPChangeTypeSQL != SPChangeCollection.SPChangeTypeSQL.MoveAway) ? m_row[5] : m_row[8]);
			if (obj is DBNull)
			{
				throw new NotSupportedException();
			}
			return (int)obj;
		}
	}

	internal SPChangeItem(SPChangeCollection changes, ArrayList rows, int rowIndex)
		: base(changes, rows, rowIndex)
	{
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.DebugOnly)]
	internal List<SPChangeChildInfo> GetDeletedChildren(SPSite site)
	{
		List<SPChangeChildInfo> list = new List<SPChangeChildInfo>();
		if (site.ContentDatabase.SchemaVersion >= new Version("16.0.5.0"))
		{
			if (base.ChangeType != SPChangeType.Delete && base.ChangeType != SPChangeType.MoveAway)
			{
				throw new InvalidOperationException();
			}
			if (DocsType != SPFileSystemObjectType.Folder)
			{
				throw new InvalidOperationException();
			}
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetChangeExInfo(base.SiteId, base.ChangeNumber);
			using SqlDataReader sqlDataReader = site.SqlSession.ExecuteReader(sPSqlCommand);
			while (sqlDataReader.Read())
			{
				list.Add(new SPChangeChildInfo
				{
					ParentDocId = sqlDataReader.GetGuid(0),
					DocId = sqlDataReader.GetGuid(1),
					DocsType = (SPFileSystemObjectType)sqlDataReader.GetByte(2),
					ETagVersion = (sqlDataReader.IsDBNull(3) ? ((int?)null) : new int?(sqlDataReader.GetInt32(3))),
					ProgId = ((sqlDataReader.FieldCount > 4 && !sqlDataReader.IsDBNull(4)) ? sqlDataReader.GetString(4) : string.Empty),
					ParentChange = this
				});
			}
		}
		return list;
	}
}
