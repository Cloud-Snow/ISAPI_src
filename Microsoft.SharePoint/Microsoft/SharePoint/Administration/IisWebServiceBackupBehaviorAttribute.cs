using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class IisWebServiceBackupBehaviorAttribute : Attribute
{
	private bool m_SupportsBackupRestore;

	private bool m_CanSelectForBackup;

	private bool m_CanSelectForRestore;

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public virtual bool CanSelectForBackup
	{
		get
		{
			return m_CanSelectForBackup;
		}
		set
		{
			m_CanSelectForBackup = value;
		}
	}

	/// <returns>Returns <see cref="T:System.UInt64" />.</returns>
	public virtual ulong DiskSizeRequired => 0uL;

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public virtual bool CanSelectForRestore
	{
		get
		{
			return m_CanSelectForRestore;
		}
		set
		{
			m_CanSelectForRestore = value;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public virtual bool CanRenameOnRestore => true;

	internal bool SupportsBackupRestore => m_SupportsBackupRestore;

	internal IisWebServiceBackupBehaviorAttribute(bool initialFlagValue)
	{
		m_CanSelectForBackup = true;
		m_CanSelectForRestore = true;
		m_SupportsBackupRestore = initialFlagValue;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="args"></param>
	public virtual bool OnAbort(object sender, SPBackupRestoreInformation args)
	{
		return true;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="args"></param>
	public virtual bool OnPrepareBackup(object sender, SPBackupInformation args)
	{
		return true;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="args"></param>
	public virtual bool OnBackup(object sender, SPBackupInformation args)
	{
		return true;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="args"></param>
	public virtual bool OnBackupComplete(object sender, SPBackupInformation args)
	{
		return true;
	}

	/// <param name="self"></param>
	public virtual void AddChildObjects(SPBackupRestoreObject self)
	{
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="args"></param>
	public virtual bool OnPreRestore(object sender, SPRestoreInformation args)
	{
		return true;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="args"></param>
	public virtual bool OnRestore(object sender, SPRestoreInformation args)
	{
		return true;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="args"></param>
	public virtual bool OnPostRestore(object sender, SPRestoreInformation args)
	{
		return true;
	}
}
