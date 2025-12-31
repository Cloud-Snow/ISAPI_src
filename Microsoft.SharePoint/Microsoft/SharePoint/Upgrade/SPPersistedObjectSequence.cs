using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Abstract class that represents the sequence that all persisted object sequences can use to inherit the default implementation of the <see cref="T:Microsoft.SharePoint.Upgrade.ISchemaVersioned" /> interface.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPPersistedObjectSequence : SPActionSequence, ISchemaVersioned
{
	private Version m_verSchema;

	/// <summary>Gets the typed upgradeable object.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Upgrade.SPPersistedUpgradableObject" /> object that represents the upgradeable object.</returns>
	protected SPPersistedUpgradableObject PersistedUpgradableObject => (SPPersistedUpgradableObject)base.UpgradableObject;

	/// <summary>Gets the schema version number of the sequence.</summary>
	/// <returns>A System.Version object that represents the version number.</returns>
	public Version TargetSchemaVersion
	{
		get
		{
			if (m_verSchema == null)
			{
				m_verSchema = ((TargetSchemaVersionAttribute)SPUtility.GetAttribute(GetType(), typeof(TargetSchemaVersionAttribute), bRequired: true)).TargetSchemaVersion;
			}
			return m_verSchema;
		}
	}

	/// <summary>Gets or sets the version number of the target schema version for the sequence.</summary>
	/// <returns>A System.Version object that represents the version number.</returns>
	public virtual Version SchemaVersion
	{
		get
		{
			return GetVersion(base.Id);
		}
		set
		{
			SetVersion(base.Id, value);
		}
	}

	protected Version GetVersion(Guid id)
	{
		if (!PersistedUpgradableObject.Versions.TryGetValue(id, out var value))
		{
			value = null;
		}
		if (value == null)
		{
			base.Log.DebugTag(2459650u, "Missing schema version for persisted object with id {0}.", id);
			value = SPConstant.MinSupportedPersistedObjectSchemaVersion;
			if (value > TargetSchemaVersion)
			{
				base.Log.InfoTag(2459651u, string.Format(CultureInfo.InvariantCulture, "Target schema version {0} for persisted object with id {1} is less than.minimum persisted object version {2}.", new object[3] { TargetSchemaVersion, id, value }));
				value = TargetSchemaVersion;
			}
			base.Log.DebugTag(2459652u, string.Format(CultureInfo.InvariantCulture, "Defaulting to version = {0} for persisted object with id {1}.", new object[2] { value, id }));
		}
		return value;
	}

	protected void SetVersion(Guid id, Version version)
	{
		PersistedUpgradableObject.Versions[id] = version;
		if (!PersistedUpgradableObject.InCoreUpdate)
		{
			PersistedUpgradableObject.Update();
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Upgrade.SPPersistedObjectSequence" /> class.</summary>
	protected SPPersistedObjectSequence()
	{
	}
}
