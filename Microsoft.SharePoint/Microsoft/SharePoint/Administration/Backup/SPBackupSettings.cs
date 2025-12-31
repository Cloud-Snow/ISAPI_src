using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Represents the configuration settings for a backup operation, including the number of threads to use.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPBackupSettings : SPBackupRestoreSettings
{
	[Persisted]
	private int m_BackupThreads = 3;

	private SPFarm m_Farm = SPFarm.Local;

	public SPFarm Farm
	{
		get
		{
			return m_Farm;
		}
		internal set
		{
			m_Farm = value;
		}
	}

	/// <summary>Gets or sets the number of threads to use for the backup operation.</summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the number of threads to use. The default is 1.</returns>
	public int BackupThreads
	{
		get
		{
			return m_BackupThreads;
		}
		set
		{
			if (value < 1 || value > 10)
			{
				throw new ArgumentException();
			}
			m_BackupThreads = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupSettings" /> class. </summary>
	public SPBackupSettings()
	{
	}

	internal SPBackupSettings(SPFarm farm)
	{
		SPBackupRestoreConfigurationSettings sPBackupRestoreConfigurationSettings = SPBackupRestoreConfigurationSettings.CreateSettings(farm);
		BackupThreads = sPBackupRestoreConfigurationSettings.BackupThreads;
	}

	internal override void LogSettings(SPBackupRestore br)
	{
		StringBuilder stringBuilder = new StringBuilder();
		base.LogSettings(br);
		stringBuilder.AppendFormat(string.Format(CultureInfo.InvariantCulture, "\t{0}: {1}{2}", new object[3]
		{
			SPResource.GetString("BackupThreadCount"),
			m_BackupThreads,
			Environment.NewLine
		}));
		br.Log(SPBackupRestoreLogSeverity.None, stringBuilder.ToString());
	}
}
