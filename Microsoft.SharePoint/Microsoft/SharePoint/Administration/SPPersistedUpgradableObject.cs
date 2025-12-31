using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Threading;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a persisted object that implements the <see cref="T:Microsoft.SharePoint.Administration.IUpgradable" /> interface.</summary>
[Guid("280E2581-1E2B-40c7-80C2-2E0032BCFBE4")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[Upgradable]
public class SPPersistedUpgradableObject : SPPersistedObject, IUpgradable, IUpgradable2
{
	[Persisted(PersistedAttributeMergeType.NonMerge)]
	private Dictionary<Guid, Version> m_Versions;

	private bool? m_CanUpgrade;

	private bool? m_NeedsUpgrade;

	private TriState m_tIsCompatible;

	private bool m_bCompatibilityInitialized;

	private bool m_Invalidated;

	[Persisted(PersistedAttributeMergeType.NonMerge)]
	private SPUpgradeContext m_UpgradeContext;

	private static SPVolatileCache<Guid, bool> s_objectsAlreadyRecorded;

	internal Dictionary<Guid, Version> Versions
	{
		get
		{
			if (m_Versions == null)
			{
				m_Versions = new Dictionary<Guid, Version>();
			}
			return m_Versions;
		}
	}

	internal SPManager UpgradeManager => SPManager.Instance;

	/// <summary>Gets a value that indicates whether the object can be upgraded.</summary>
	/// <returns>true if the object can be upgraded; otherwise, false. </returns>
	public virtual bool CanUpgrade
	{
		get
		{
			if (!m_CanUpgrade.HasValue)
			{
				m_CanUpgrade = UpgradeManager.CanUpgrade(this);
			}
			else
			{
				UpgradeManager.Log.VerboseTag(2458134u, string.Format(CultureInfo.InvariantCulture, "Using cached [{0}] CanUpgrade value: {1}.", new object[2] { this, m_CanUpgrade }));
			}
			return m_CanUpgrade.Value;
		}
	}

	public virtual TriState IsBackwardsCompatible
	{
		get
		{
			if (!m_bCompatibilityInitialized || (m_tIsCompatible != TriState.True && SPThreadContext.Items["SCHEMA_TEST_IN_PROGRESS"] != null))
			{
				m_tIsCompatible = UpgradeManager.IsBackwardsCompatible(this, bRecurse: false);
				m_bCompatibilityInitialized = true;
			}
			else
			{
				UpgradeManager.Log.VerboseTag(2458135u, string.Format(CultureInfo.InvariantCulture, "Using cached [{0}] IsBackwardsCompatible value: {1}.", new object[2] { this, m_tIsCompatible }));
			}
			return m_tIsCompatible;
		}
		set
		{
			m_tIsCompatible = value;
			m_bCompatibilityInitialized = true;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the object should be upgraded, considering the children of the object.</summary>
	/// <returns>true if the object should be upgraded; otherwise, false.</returns>
	public bool NeedsUpgradeIncludeChildren => UpgradeManager.NeedsUpgrade(this, bRecurse: true);

	/// <summary>Gets or sets a Boolean value that specifies whether the object needs to be upgraded.</summary>
	/// <returns>true if the object needs to be upgraded; otherwise, false.</returns>
	public virtual bool NeedsUpgrade
	{
		get
		{
			if (!m_NeedsUpgrade.HasValue)
			{
				if (!base.WasCreated && !m_Invalidated)
				{
					m_NeedsUpgrade = false;
				}
				else
				{
					m_NeedsUpgrade = UpgradeManager.NeedsUpgrade(this, bRecurse: false);
				}
			}
			else
			{
				UpgradeManager.Log.VerboseTag(2458136u, string.Format(CultureInfo.InvariantCulture, "Using cached [{0}] NeedsUpgrade value: {1}.", new object[2] { this, m_NeedsUpgrade }));
			}
			return m_NeedsUpgrade.Value;
		}
		set
		{
			if (!value)
			{
				m_NeedsUpgrade = false;
				try
				{
					UpgradeManager.NeedsUpgradeFalse(this);
					return;
				}
				catch (SPUpdatedConcurrencyException ex)
				{
					UpgradeManager.Log.InfoTag(2458137u, string.Format(CultureInfo.InvariantCulture, "An attempt to set NeedsUpgradeFalse on the object {0} has failed with a concurrency exception.  One attempt will be made to retry the operation. Exception info: {1}.", new object[2] { this, ex }));
					SPPersistedObject o = base.Farm.GetObject(base.Id);
					UpgradeManager.NeedsUpgradeFalse(o);
					return;
				}
				catch (Exception ex2)
				{
					UpgradeManager.Log.InfoTag(2458138u, string.Format(CultureInfo.InvariantCulture, "An attempt to set NeedsUpgradeFalse on the object {0} has failed with a unexpected exception.  Exception info: {1}.", new object[2] { this, ex2 }));
					throw;
				}
			}
			if (!base.WasCreated)
			{
				m_NeedsUpgrade = true;
			}
		}
	}

	internal bool NeedsUpgradeOutOfCompatibilityRange
	{
		get
		{
			if (NeedsUpgrade)
			{
				return IsBackwardsCompatible != TriState.True;
			}
			return false;
		}
	}

	/// <summary>Gets additional upgrade context. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Upgrade.SPUpgradeContext" /> object that represents additional upgrade context.</returns>
	public virtual SPUpgradeContext UpgradeContext
	{
		get
		{
			if (m_UpgradeContext == null)
			{
				m_UpgradeContext = new SPUpgradeContext();
			}
			return m_UpgradeContext;
		}
	}

	internal string UpgradeDeniedMessage { get; set; }

	public bool ShouldDeferUpgradeActions
	{
		get
		{
			string text = UpgradeContext["DeferUpgradeActions"];
			bool flag = text != null && 0 == string.Compare(text, "true", StringComparison.OrdinalIgnoreCase);
			ULS.SendTraceTag(3019096u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "ShouldDeferUpgradeActions on object '{0}' is '{1}'.", base.Name, flag);
			return flag;
		}
		set
		{
			if (value)
			{
				if (IsBackwardsCompatible == TriState.False)
				{
					string text = base.Farm.UpgradeContext["ForceDeferUpgradeActions"];
					if (text == null || 0 != string.Compare(text, "true", StringComparison.OrdinalIgnoreCase))
					{
						string text2 = string.Format(CultureInfo.InvariantCulture, "Upgrade actions on object '{0}' cannot be deferred when it is not backwards compatible.", new object[1] { base.Name });
						ULS.SendTraceTag(3019097u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Unexpected, text2);
						throw new SPUpgradeException(text2);
					}
					string output = string.Format(CultureInfo.InvariantCulture, "Upgrade actions on object '{0}' is not backwards compatible, but forcely disabled because 'ForceDeferUpgradeActions' is set in Farm UpgradeContext", new object[1] { base.Name });
					ULS.SendTraceTag(3213091u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Unexpected, output);
				}
				UpgradeContext["DeferUpgradeActions"] = value.ToString();
			}
			else
			{
				UpgradeContext["DeferUpgradeActions"] = null;
			}
		}
	}

	private void SendSystemEvent(Guid Id, string error, bool critical)
	{
		if (s_objectsAlreadyRecorded == null)
		{
			SPVolatileCache<Guid, bool> value = new SPVolatileCache<Guid, bool>();
			Interlocked.CompareExchange(ref s_objectsAlreadyRecorded, value, null);
		}
		if (!s_objectsAlreadyRecorded.ContainsKey(Id))
		{
			s_objectsAlreadyRecorded[Id] = true;
			if (critical)
			{
				ULSEvent.eventULS5617.Send(error);
			}
			else
			{
				ULS.SendTraceTag(1667445864u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, error);
			}
		}
	}

	public void ValidateBackwardsCompatibility()
	{
		if (SPThreadContext.Items["SCHEMA_TEST_IN_PROGRESS"] != null)
		{
			return;
		}
		SPThreadContext.Items["SCHEMA_TEST_IN_PROGRESS"] = true;
		try
		{
			if (NeedsUpgrade)
			{
				if (IsBackwardsCompatible == TriState.True)
				{
					string error = SPResource.GetString(SPGlobal.ServerCulture, "CompatibleNeedsUpgrade", ToString());
					SendSystemEvent(base.Id, error, critical: false);
				}
				else if (IsBackwardsCompatible == TriState.False)
				{
					string error = SPResource.GetString(SPGlobal.ServerCulture, "IncompatibleNeedsUpgrade", base.Name);
					SendSystemEvent(base.Id, error, critical: true);
					throw new SPUpgradeCompatibilityException(error);
				}
			}
			if (IsBackwardsCompatible == TriState.NA)
			{
				string error = SPResource.GetString(SPGlobal.ServerCulture, "UnsupportedUpgrade", ToString());
				SendSystemEvent(base.Id, error, critical: true);
				throw new SPUpgradeCompatibilityException(error);
			}
		}
		catch (Exception ex)
		{
			if (!(ex is SPUpgradeCompatibilityException))
			{
				ULS.SendTraceTag(2097440u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.Monitorable, "Unexpected error while verifying backwards compatibility for [{0}] [{1}]: {2}", this, base.Id, ex);
			}
			throw;
		}
		finally
		{
			SPThreadContext.Items["SCHEMA_TEST_IN_PROGRESS"] = null;
		}
	}

	/// <summary>Upgrades the object.</summary>
	public virtual void Upgrade()
	{
		Upgrade(recursively: true);
	}

	/// <summary>Upgrades the object, and if a Boolean parameter equals true, recursively upgrades all descendants of the current object.</summary>
	/// <param name="recursively">true to update the database recursively; otherwise, false.</param>
	public virtual void Upgrade(bool recursively)
	{
		SPObjectStatus sPObjectStatus = base.Status;
		try
		{
			SPPersistedObject sPPersistedObject = this;
			if (sPPersistedObject.ConfigurationDatabase != null && sPPersistedObject.Farm != null && !SPManager.Instance.ShouldObjectBeExcluded(this))
			{
				UpgradeManager.Log.InfoTag(2458139u, string.Format(CultureInfo.InvariantCulture, "Preparing to upgrade PersistedUpgradableObject: {0}.  This object's current status is {1}. Setting it to Upgrading.", new object[2]
				{
					ToString(),
					sPObjectStatus
				}));
				sPPersistedObject.Status = SPObjectStatus.Upgrading;
				try
				{
					sPPersistedObject.Update();
				}
				catch (SPUpdatedConcurrencyException ex)
				{
					UpgradeManager.Log.InfoTag(2458140u, string.Format(CultureInfo.InvariantCulture, "An attempt to mark the object, {0}, as upgrading has failed with a concurrency exception.  One attempt will be made to retry the operation. Exception info: {1}", new object[2] { this, ex }));
					sPPersistedObject = sPPersistedObject.Farm.GetObject(sPPersistedObject.Id);
					sPPersistedObject.Status = SPObjectStatus.Upgrading;
					sPPersistedObject.Update();
				}
			}
			else
			{
				UpgradeManager.Log.InfoTag(7890058u, string.Format(CultureInfo.InvariantCulture, "Preparing to upgrade PersistedUpgradableObject: {0}.  Skip updating the object s current status {1} to Upgrading.", new object[2]
				{
					ToString(),
					sPObjectStatus
				}));
			}
			UpgradeManager.Upgrade(sPPersistedObject, recursively);
		}
		finally
		{
			SPPersistedObject sPPersistedObject2 = base.Farm.GetObject(base.Id);
			if (sPPersistedObject2.Status != SPObjectStatus.Online)
			{
				if (sPObjectStatus == SPObjectStatus.Upgrading)
				{
					sPObjectStatus = SPObjectStatus.Online;
				}
				base.Status = sPObjectStatus;
				if (base.ConfigurationDatabase != null && base.Farm != null)
				{
					UpgradeManager.Log.InfoTag(2458141u, string.Format(CultureInfo.InvariantCulture, "Resetting the status of PersistedUpgradableObject: {0} to {1}.", new object[2]
					{
						ToString(),
						sPObjectStatus
					}));
					try
					{
						Update();
						Invalidate();
					}
					catch (Exception ex2)
					{
						UpgradeManager.Log.InfoTag(2458142u, string.Format(CultureInfo.InvariantCulture, "An attempt to restore the status of the object, {0}, has failed with an exception.  One attempt will be made to retry the operation. Exception: {1}", new object[2] { this, ex2 }));
						SPPersistedObject sPPersistedObject3 = base.Farm.GetObject(base.Id);
						sPPersistedObject3.Status = sPObjectStatus;
						sPPersistedObject3.Update();
						Invalidate();
					}
				}
				else
				{
					UpgradeManager.Log.InfoTag(2458143u, string.Format(CultureInfo.InvariantCulture, "The object, {0}, has no configuration database or farm.  Its status cannot be restored.  This object's pre-upgrade status was {1}.", new object[2] { this, sPObjectStatus }));
				}
			}
			else
			{
				UpgradeManager.Log.InfoTag(7890059u, string.Format(CultureInfo.InvariantCulture, "Skip updating status of object {0}. Current status {1}.", new object[2]
				{
					ToString(),
					sPObjectStatus
				}));
			}
		}
		UpgradeManager.Log.InfoTag(2458144u, string.Format(CultureInfo.InvariantCulture, "Finished upgrading {0}.", new object[1] { this }));
	}

	/// <summary>Invalidates computed property values of the <see cref="T:Microsoft.SharePoint.Upgrade.IUpgradable" /> interface.</summary>
	public virtual void Invalidate()
	{
		UpgradeManager.Invalidate(this);
		m_CanUpgrade = null;
		InvalidateCompatibility();
		m_Invalidated = true;
	}

	internal void InvalidateCompatibility()
	{
		m_NeedsUpgrade = null;
		m_bCompatibilityInitialized = false;
	}

	public SPPersistedUpgradableObject()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPPersistedUpgradableObject" /> class based on the specified name and parent object.</summary>
	/// <param name="name">A string that contains the name of the new object.</param>
	/// <param name="parent">An <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> object that represents the parent object.</param>
	protected SPPersistedUpgradableObject(string name, SPPersistedObject parent)
		: base(name, parent)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPPersistedUpgradableObject" /> class based on the specified name, parent object, and ID.</summary>
	/// <param name="name">A string that contains the name of the new object.</param>
	/// <param name="parent">An <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> object that represents the parent object.</param>
	/// <param name="id">A System.Guid that identifies the new object.</param>
	protected SPPersistedUpgradableObject(string name, SPPersistedObject parent, Guid id)
		: base(name, parent, id)
	{
	}

	internal SPPersistedUpgradableObject(ISPPersistedStoreProvider persistedStoreProvider)
		: base(persistedStoreProvider)
	{
	}
}
