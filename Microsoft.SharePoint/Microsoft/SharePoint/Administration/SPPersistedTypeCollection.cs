using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPPersistedTypeCollection : IEnumerable
{
	private SPFarm m_Farm;

	private Guid m_TypeId;

	protected SPFarm Farm => m_Farm;

	public SPPersistedTypeCollection(SPFarm farm, Type type)
	{
		if (farm == null)
		{
			throw new ArgumentNullException("farm");
		}
		if (type == null)
		{
			throw new ArgumentNullException("type");
		}
		m_Farm = farm;
		m_TypeId = type.GUID;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator GetEnumerator()
	{
		using SqlDataReader dr = InitializeFromDatabase();
		while (dr.Read())
		{
			yield return m_Farm.GetObject(dr.GetGuid(0));
		}
	}

	protected SqlDataReader InitializeFromDatabase()
	{
		using SPSqlCommand sPSqlCommand = SPStoredProceduresConfig.proc_getObjectsByBaseClass(m_TypeId, null);
		return m_Farm.ConfigurationDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection);
	}
}
/// <typeparam name="T"></typeparam>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPPersistedTypeCollection<T> : SPPersistedTypeCollection, IEnumerable<T>, IEnumerable where T : SPPersistedObject, new()
{
	public SPPersistedTypeCollection(SPFarm farm)
		: base(farm, typeof(T))
	{
	}

	public SPPersistedTypeCollection(SPFarm farm, Type subType)
		: base(farm, subType)
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public new IEnumerator<T> GetEnumerator()
	{
		using SqlDataReader dr = InitializeFromDatabase();
		while (dr.Read())
		{
			yield return (T)base.Farm.GetObject(dr.GetGuid(0));
		}
	}
}
