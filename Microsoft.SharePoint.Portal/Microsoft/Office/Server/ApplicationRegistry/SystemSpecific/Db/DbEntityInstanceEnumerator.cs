using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.Runtime;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.SystemSpecific.Db;

/// <summary>Supports a single iteration over a collection of adapter-specific database entity instances.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class DbEntityInstanceEnumerator : IEntityInstanceEnumerator, IEnumerator<IEntityInstance>, IDisposable, IEnumerator
{
	private IDataReader dataReader;

	private SharedEntityState sharedEntityState;

	private bool disposed;

	/// <summary>When overridden in a derived class, returns the SharedEntityState object for the entity instances in the enumerator. </summary>
	/// <returns>The SharedEntityState object representing the shared entity state information for the entity instances in the enumerator.</returns>
	public SharedEntityState SharedEntityState => sharedEntityState;

	IEntityInstance IEnumerator<IEntityInstance>.Current => (IEntityInstance)Current;

	/// <summary>When overridden in a derived class, returns the value of the current database entity instance in the enumerator. </summary>
	/// <returns>An object representing the current entity instance.</returns>
	public virtual object Current
	{
		get
		{
			DataColumnCollection columns = sharedEntityState.DataTableForm.Columns;
			DbAdapterObject dbAdapterObject = new DbAdapterObject(columns.Count);
			foreach (DataColumn item in columns)
			{
				object obj = null;
				try
				{
					obj = dataReader[item.ColumnName];
					if (obj == DBNull.Value)
					{
						obj = null;
					}
					if (obj == null || obj.GetType().Equals(item.DataType) || obj.GetType().IsSubclassOf(item.DataType))
					{
						dbAdapterObject[item.ColumnName] = obj;
						continue;
					}
					if (item.DataType.Equals(typeof(string)))
					{
						dbAdapterObject[item.ColumnName] = obj.ToString();
						continue;
					}
					throw new RuntimeException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_DbEntityInstanceEnumerator_MismatchedFieldTypes), new object[3]
					{
						item,
						item.DataType.FullName,
						obj.GetType().FullName
					}));
				}
				catch (IndexOutOfRangeException inner)
				{
					throw new RuntimeException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_DbEntityInstanceEnumerator_MissingField), new object[1] { item.ColumnName }), inner);
				}
			}
			IEntityInstance entityInstance = null;
			try
			{
				return (IEntityInstance)SharedEntityState.LobSystem.SystemEntityConstructor.Invoke(new object[2] { sharedEntityState, dbAdapterObject });
			}
			catch (TargetInvocationException ex)
			{
				if (PortalLog.ShouldLog(PortalLogLevel.Critical, ULSCat.msoulscat_SPS_BusinessData))
				{
					PortalLog.LogStringTag(925987950u, ULSCat.msoulscat_SPS_BusinessData, "Error while instantiating IEntityInstance in DbEntityInstanceEnumerator: ");
					Exception ex2 = ex;
					int num = 1;
					while (ex2 != null)
					{
						PortalLog.LogStringTag(925987951u, ULSCat.msoulscat_SPS_BusinessData, "Inner exception " + num + ": ");
						PortalLog.LogStringTag(925987952u, ULSCat.msoulscat_SPS_BusinessData, ex2.ToString());
						ex2 = ex2.InnerException;
						num = checked(num + 1);
					}
				}
				throw ex.InnerException;
			}
		}
	}

	internal DbEntityInstanceEnumerator(IDataReader dataReader, SharedEntityState sharedEntityState)
	{
		if (sharedEntityState == null)
		{
			throw new ArgumentNullException("sharedEntityState");
		}
		if (dataReader == null)
		{
			throw new ArgumentNullException("dataReader");
		}
		this.sharedEntityState = sharedEntityState;
		this.dataReader = dataReader;
	}

	/// <summary>Allows the enumerator to perform cleanup operations before the memory allocated for the enumerator is reclaimed automatically. </summary>
	~DbEntityInstanceEnumerator()
	{
		Dispose(disposing: false);
	}

	/// <summary>When overridden in a derived class, sets the enumerator to its initial position, which is before the first element in the collection. </summary>
	public void Reset()
	{
	}

	/// <summary>When overridden in a derived class, advances the enumerator to the next element of the collection.</summary>
	/// <returns>true if the enumerator was successfully advanced to the next element; false if the enumerator has passed the end of the collection.</returns>
	public virtual bool MoveNext()
	{
		return dataReader.Read();
	}

	/// <summary>Releases all resources used by the enumerator. </summary>
	/// <param name="disposing">true if resources are released by the enumerator; otherwise, false.</param>
	protected virtual void Dispose(bool disposing)
	{
		if (!disposed)
		{
			disposed = true;
			if (disposing)
			{
				GC.SuppressFinalize(this);
			}
		}
	}

	/// <summary>Releases all resources used by the enumerator. </summary>
	public void Dispose()
	{
		Dispose(disposing: true);
	}

	/// <summary>Closes the enumerator. </summary>
	public void Close()
	{
		dataReader.Close();
	}
}
