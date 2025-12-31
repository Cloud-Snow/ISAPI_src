using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Abstract class that represents an upgrade action, which is a self-contained operation that describes an upgrade transformation.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPAction
{
	private SPLog m_log;

	private SPSequence m_sequence;

	private object m_oUpgradable;

	private TargetSchemaVersionAttribute m_verAttribute;

	private Version m_verSchema;

	private Version m_verFromBuild;

	private Version m_verToBuild;

	private Type m_type;

	internal TargetSchemaVersionAttribute VersionAttribute
	{
		get
		{
			if (m_verAttribute == null)
			{
				m_verAttribute = SPUtility.GetAttribute(Type, typeof(TargetSchemaVersionAttribute), bRequired: true) as TargetSchemaVersionAttribute;
			}
			return m_verAttribute;
		}
	}

	/// <summary>Gets the Windows SharePoint Services upgrade manager object.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Upgrade.SPManager" /> object that represents the upgrade manager.</returns>
	protected SPManager Manager => SPManager.Instance;

	/// <summary>Gets the sequence object that represents the upgrade sequence.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Upgrade.SPSequence" /> object that represents the sequence.</returns>
	protected SPSequence SPSequence => m_sequence;

	/// <summary>Gets an object representing the object that is being upgraded through the action.</summary>
	/// <returns>An object that represents the upgrade object.</returns>
	protected object UpgradableObject => m_oUpgradable;

	/// <summary>Gets the schema version to which the Windows SharePoint Services installation is being upgraded.</summary>
	/// <returns>A System.Version object that represents the schema version.</returns>
	protected internal Version TargetSchemaVersion
	{
		get
		{
			if (m_verSchema == null)
			{
				m_verSchema = VersionAttribute.TargetSchemaVersion;
			}
			return m_verSchema;
		}
	}

	/// <summary>Gets the version number of the build that is being upgraded.</summary>
	/// <returns>A System.Version object that represents the build version.</returns>
	protected internal Version FromBuildVersion
	{
		get
		{
			if (m_verFromBuild == null)
			{
				m_verFromBuild = VersionAttribute.FromBuildVersion;
			}
			return m_verFromBuild;
		}
	}

	/// <summary>Gets the version number of the build to which the Windows SharePoint Services installation is being upgraded.</summary>
	/// <returns>A System.Version object that represents the build version.</returns>
	protected internal Version ToBuildVersion
	{
		get
		{
			if (m_verToBuild == null)
			{
				m_verToBuild = VersionAttribute.ToBuildVersion;
			}
			return m_verToBuild;
		}
	}

	[Obsolete("Gradual Upgrade is not supported in the current version of SharePoint.")]
	protected internal bool HonorTargetSchemaVersion => false;

	/// <summary>Gets the log of the upgrade.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Upgrade.SPLog" /> object that represents the log.</returns>
	public SPLog Log
	{
		get
		{
			if (m_log == null)
			{
				m_log = SPLog.GetInstance(string.Format(CultureInfo.InvariantCulture, "{0} ({1})", new object[2] { Type.Name, TargetSchemaVersion }));
			}
			return m_log;
		}
	}

	/// <summary>Gets the type of object that is being upgraded through the action.</summary>
	/// <returns>A System.Type object that represents the type of object.</returns>
	protected internal Type Type
	{
		get
		{
			if (m_type == null)
			{
				m_type = GetType();
			}
			return m_type;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the upgrade action should run.</summary>
	/// <returns>true if the upgrade action should run; otherwise, false.</returns>
	public virtual bool ShouldRun => true;

	/// <summary>Gets a string that contains a description for the action.</summary>
	/// <returns>A string that contains the description.</returns>
	public virtual string Description => string.Empty;

	/// <summary>Initializes the upgrade action based on the specified object and sequence.</summary>
	/// <param name="o">An object that represents the object to upgrade.</param>
	/// <param name="sequence">An <see cref="T:Microsoft.SharePoint.Upgrade.SPSequence" /> object that represents the sequence.</param>
	public virtual void Initialize(object o, SPSequence sequence)
	{
		m_oUpgradable = o;
		m_sequence = sequence;
	}

	/// <summary>Executes the upgrade logic for the action.</summary>
	public abstract void Upgrade();

	/// <summary>Commits the upgrade action.</summary>
	public abstract void Commit();

	/// <summary>Rolls back the upgrade action.</summary>
	public abstract void Rollback();

	/// <summary>Releases all unmanaged resources used by the upgrade action.</summary>
	public virtual void Dispose()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Upgrade.SPAction" /> class.</summary>
	protected SPAction()
	{
	}
}
