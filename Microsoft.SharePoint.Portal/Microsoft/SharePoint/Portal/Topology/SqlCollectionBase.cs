using System;
using System.Collections;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Obsolete. Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public abstract class SqlCollectionBase : IEnumerable
{
	/// <summary>Obsolete. Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public sealed class SqlEnumerator : IEnumerator, IDisposable
	{
		private SqlCollectionBase m_SqlCollection;

		private SqlDataReader m_dr;

		private bool m_IsDisposed;

		/// <summary>Obsolete.</summary>
		public object Current
		{
			get
			{
				if (m_IsDisposed)
				{
					throw new ObjectDisposedException(null);
				}
				return m_SqlCollection.CreateSqlCollectionItem(m_dr);
			}
		}

		internal SqlEnumerator(SqlCollectionBase sqlCollection)
		{
			m_SqlCollection = sqlCollection;
			m_dr = sqlCollection.InitializeSqlCollection();
		}

		~SqlEnumerator()
		{
			Dispose();
		}

		/// <summary>Obsolete.</summary>
		public void Dispose()
		{
			if (!m_IsDisposed)
			{
				m_IsDisposed = true;
				if (m_dr != null)
				{
					m_dr.Close();
				}
				GC.SuppressFinalize(this);
			}
		}

		/// <summary>Obsolete.</summary>
		public bool MoveNext()
		{
			if (m_IsDisposed)
			{
				throw new ObjectDisposedException(null);
			}
			if (m_dr.Read())
			{
				return true;
			}
			m_dr.Close();
			return false;
		}

		/// <summary>Obsolete.</summary>
		public void Reset()
		{
			if (m_IsDisposed)
			{
				throw new ObjectDisposedException(null);
			}
			m_dr.Close();
			m_dr = m_SqlCollection.InitializeSqlCollection();
		}
	}

	/// <summary>Obsolete.</summary>
	public virtual bool IsEmpty
	{
		get
		{
			using SqlEnumerator sqlEnumerator = new SqlEnumerator(this);
			return !sqlEnumerator.MoveNext();
		}
	}

	/// <summary>Obsolete.</summary>
	protected abstract SqlDataReader InitializeSqlCollection();

	/// <summary>Obsolete.</summary>
	/// <param name="dr"></param>
	protected abstract object CreateSqlCollectionItem(SqlDataReader dr);

	/// <summary>Obsolete.</summary>
	public virtual IEnumerator GetEnumerator()
	{
		return new SqlEnumerator(this);
	}

	/// <summary>Obsolete.</summary>
	protected SqlCollectionBase()
	{
	}
}
