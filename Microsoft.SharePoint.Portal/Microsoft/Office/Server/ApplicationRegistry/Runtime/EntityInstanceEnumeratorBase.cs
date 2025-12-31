using System;
using System.Collections;
using System.Collections.Generic;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Provides a base class for entity instance enumerators in the Business Data Catalog.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class EntityInstanceEnumeratorBase : IEntityInstanceEnumerator, IEnumerator<IEntityInstance>, IDisposable, IEnumerator
{
	private bool disposed;

	private SharedEntityState sharedEntityState;

	private IEnumerator enumeratorFromAdapter;

	/// <summary>When overridden in a derived class, returns the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Runtime.SharedEntityState" /> object for the entity instances in the enumerator. </summary>
	/// <returns>The SharedEntityState object representing the shared entity state information for the entity instances in the enumerator.</returns>
	public SharedEntityState SharedEntityState => sharedEntityState;

	object IEnumerator.Current => Current;

	/// <summary>When overridden in a derived class, returns the value of the current entity instance in the enumerator. </summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Runtime.IEntityInstance" /> object representing the current entity instance.</returns>
	public virtual IEntityInstance Current
	{
		get
		{
			IEntityInstance entityInstance = null;
			try
			{
				return (IEntityInstance)SharedEntityState.LobSystem.SystemEntityConstructor.Invoke(new object[2] { sharedEntityState, enumeratorFromAdapter.Current });
			}
			catch (TargetInvocationException ex)
			{
				if (PortalLog.ShouldLog(PortalLogLevel.Critical, ULSCat.msoulscat_SPS_BusinessData))
				{
					PortalLog.LogStringTag(925987697u, ULSCat.msoulscat_SPS_BusinessData, "Error while instantiating IEntityInstance in EntityInstanceEnumeratorBase: ");
					Exception ex2 = ex;
					int num = 1;
					while (ex2 != null)
					{
						PortalLog.LogStringTag(925987698u, ULSCat.msoulscat_SPS_BusinessData, "Inner exception " + num + ": ");
						PortalLog.LogStringTag(925987699u, ULSCat.msoulscat_SPS_BusinessData, ex2.ToString());
						ex2 = ex2.InnerException;
						num = checked(num + 1);
					}
				}
				throw ex.InnerException;
			}
		}
	}

	/// <summary>Creates a new EntityInstanceEnumeratorBase object for the specified native enumerator object from the back-end application and <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Runtime.SharedEntityState" /> object. </summary>
	/// <param name="lobAdapterEnumerator">The raw enumerator object from the back-end application</param>
	/// <param name="sharedEntityState">The SharedEntityState object for the entity instance enumerator.</param>
	public EntityInstanceEnumeratorBase(IEnumerator lobAdapterEnumerator, SharedEntityState sharedEntityState)
	{
		this.sharedEntityState = sharedEntityState;
		enumeratorFromAdapter = lobAdapterEnumerator;
	}

	/// <summary>Allows the enumerator to perform cleanup operations before the memory allocated for the enumerator is automatically reclaimed. </summary>
	~EntityInstanceEnumeratorBase()
	{
		Dispose(disposing: false);
	}

	/// <summary>When overridden in a derived class, sets the enumerator to its initial position, which is before the first element in the collection. </summary>
	public virtual void Reset()
	{
		throw new NotSupportedException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_EntityInstanceEnumeratorBase_cs0));
	}

	/// <summary>When overridden in a derived class, advances the enumerator to the next element of the collection.</summary>
	/// <returns>true if the enumerator successfully advances to the next element; false if the enumerator passes the end of the collection.</returns>
	public virtual bool MoveNext()
	{
		return enumeratorFromAdapter.MoveNext();
	}

	/// <summary>Releases all resources used by the enumerator. </summary>
	/// <param name="disposing">true or false depending on whether resources are released by the enumerator.</param>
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

	/// <summary>When overridden in a derived class, closes the enumerator. </summary>
	public virtual void Close()
	{
	}
}
