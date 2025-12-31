using System;
using System.Data.SqlClient;
using System.IO;
using System.Runtime.CompilerServices;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Provides information about a backup or restore job that is running or has just completed. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPBackupRestoreInformation
{
	private const string SPObjectGroup = "SPObjectGroup";

	private SPPercentage m_CurrentProgress;

	private SPBackupRestoreParameterCollection m_Parameters;

	private DateTime m_LastUpdate;

	private SPFileNameGenerator m_FileGenerator;

	private string m_FailureMessage;

	private SPBackupRestore m_BackupRestore;

	private SPBackupRestoreObject m_BackupRestoreObject;

	private bool m_IsReadOnly = true;

	internal bool IsReadOnly
	{
		get
		{
			return m_IsReadOnly;
		}
		set
		{
			m_IsReadOnly = false;
		}
	}

	/// <summary>Gets or sets the backup object that is the result of the current operation (if the operation is a backup), or is the source of the current operation (if the operation is a restore).</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObject" /> that represents the output of a backup operation or the input of a restore operation. </returns>
	public SPBackupRestoreObject Self
	{
		get
		{
			return m_BackupRestoreObject;
		}
		internal set
		{
			m_BackupRestoreObject = value;
		}
	}

	/// <summary>Gets the highest level content component in the backup object. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObject" /> that represents the root object of the tree of possible backup or restore components. </returns>
	public SPBackupRestoreObject BackupRestoreRoot
	{
		get
		{
			SPBackupRestoreObject sPBackupRestoreObject = Self;
			if (sPBackupRestoreObject != null)
			{
				while (sPBackupRestoreObject.Parent != null)
				{
					sPBackupRestoreObject = sPBackupRestoreObject.Parent;
				}
			}
			return sPBackupRestoreObject;
		}
	}

	/// <summary>Gets the parent backup object of the current operation's backup object. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObject" /> that represents the parent of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObject" /> object that is itself the result of the current operation (if the operation is a backup), or is the source of the current operation (if the operation is a restore). </returns>
	public SPBackupRestoreObject Parent
	{
		get
		{
			SPBackupRestoreObject result = null;
			if (Self != null)
			{
				result = Self.Parent;
			}
			return result;
		}
	}

	/// <summary>Gets the immediate children of the backup object. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObjectCollection" /> that represents the immediate child <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObject" /> objects of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObject" /> object that is itself the result of the current operation (if the operation is a backup), or is the source of the current operation (if the operation is a restore).</returns>
	public SPBackupRestoreObjectCollection Children
	{
		get
		{
			SPBackupRestoreObjectCollection result = null;
			if (Self != null)
			{
				result = Self.Children;
			}
			return result;
		}
	}

	/// <summary>Gets a value that specifies at what points the operation should report its progress. </summary>
	/// <returns>A <see cref="T:System.Int32" />, from 1 to 100, that represents, as a percentage interval of the whole operation, when the operation should report its progress.</returns>
	public int UpdateProgress => m_BackupRestore.UpdateProgress;

	/// <summary>Gets the UNC path where the backup is stored. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the full directory where the output of the backup operation, or the source of the restore operation, is stored; for example, \\server_name\folder_name or C:\folder_name.</returns>
	public string Location => m_BackupRestore.BackupDevice.Location;

	internal SPBackupDevice BackupDevice => m_BackupRestore.BackupDevice;

	/// <summary>Do not use. </summary>
	/// <returns>false in all cases.</returns>
	[Obsolete("IsRestart is not supported.")]
	public bool IsRestart => false;

	/// <summary>Gets a value that specifies whether the operation is a backup or a restore. </summary>
	/// <returns>true if the operation is a backup; otherwise, false, which means the operation is a restore.</returns>
	public bool IsBackup => m_BackupRestore.IsBackup;

	/// <summary>Gets the backup method of the job. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupMethodType" /> that identifies whether the backup is full or differential. </returns>
	public SPBackupMethodType BackupMethod => m_BackupRestore.BackupMethod;

	internal SPBackupRestore BackupRestore => m_BackupRestore;

	/// <summary>Gets a value that indicates whether the operation has failed. </summary>
	/// <returns>true if the operation has failed; otherwise, false. The default is false.</returns>
	public bool IsFailure => !string.IsNullOrEmpty(FailureMessage);

	/// <summary>Gets or sets a message explaining why the operation has failed. </summary>
	/// <returns>A <see cref="T:System.String" /> that reports a failure. </returns>
	public string FailureMessage
	{
		get
		{
			return m_FailureMessage;
		}
		set
		{
			m_FailureMessage = value;
		}
	}

	public SPBackupRestoreParameterCollection Parameters => m_Parameters;

	/// <summary>Gets or sets, as a percentage of the whole job, the degree to which the backup or restore operation is complete. </summary>
	/// <returns>A <see cref="T:System.Int32" /> from 0 to 100. </returns>
	public int CurrentProgress
	{
		get
		{
			return m_CurrentProgress.Value;
		}
		set
		{
			m_LastUpdate = DateTime.UtcNow;
			m_CurrentProgress.Value = value;
			Log(DeploymentLogSeverity.Progress, SPResource.GetString("PercentDone", value));
		}
	}

	/// <summary>Gets a value that specifies that last time <see cref="P:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreInformation.CurrentProgress" /> was updated. </summary>
	/// <returns>A <see cref="T:System.DateTime" /> that represents the last time that the progress measure of the operation was updated. </returns>
	public DateTime LastUpdate => m_LastUpdate;

	public string ObjectGroup
	{
		get
		{
			return GetParameter("SPObjectGroup");
		}
		set
		{
			SetParameter("SPObjectGroup", value);
		}
	}

	[MethodImpl(MethodImplOptions.Synchronized)]
	private static string GenerateNextFileName(SPBackupRestore br, SPFileNameGenerator fileGenerator)
	{
		string text = null;
		bool flag = false;
		try
		{
			using (SecurityContext.RevertToSelf())
			{
				while (!flag)
				{
					text = fileGenerator.NextFileName();
					FileInfo fileInfo = new FileInfo(br.BackupDevice.Location + text);
					if (!fileInfo.Exists)
					{
						FileStream fileStream = fileInfo.Create();
						fileStream.Close();
						flag = true;
					}
				}
				return text;
			}
		}
		catch
		{
			throw;
		}
	}

	internal SPBackupRestoreInformation(SPBackupRestore backupRestore, SPBackupRestoreObject self)
	{
		m_BackupRestoreObject = self;
		m_FileGenerator = backupRestore.FileGenerator;
		m_BackupRestore = backupRestore;
		m_Parameters = new SPBackupRestoreParameterCollection();
		m_CurrentProgress = new SPPercentage();
		m_LastUpdate = DateTime.UtcNow;
	}

	/// <summary>Writes the specified <see cref="T:System.Data.SqlClient.SqlCommand" /> as a string to the administration log file.</summary>
	/// <param name="command">The SQL command that is logged.</param>
	public void Log(SqlCommand command)
	{
		if (command == null)
		{
			throw new ArgumentNullException("command");
		}
		Log(DeploymentLogSeverity.Verbose, SPSqlBackupRestoreConnection.SqlCommandToString(command));
	}

	/// <summary>Writes an error, warning, or informational message to the administration log file.</summary>
	/// <param name="severity">A value indicating whether the <paramref name="message" /> is an error, warning, or just informational.</param>
	/// <param name="message">The message that is logged.</param>
	public void Log(SPBackupRestoreLogSeverity severity, string message)
	{
		Log((DeploymentLogSeverity)severity, message);
	}

	/// <summary>Gets the name of the backup file that contains the specified file. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the backup file that contains the backed up copy of <paramref name="name" />. </returns>
	/// <param name="name">The name of a source file that is contained in a backed up file.</param>
	public string ReverseFileMapping(string name)
	{
		return Parameters[name].Value;
	}

	/// <summary>Generates a unique name for the backup file that contains the specified source file.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the backup file that contains the backed up copy of <paramref name="name" />. </returns>
	/// <param name="name">The name of the source file. </param>
	public string GenerateFileMapping(string name)
	{
		string text = GenerateNextFileName(m_BackupRestore, m_FileGenerator);
		SetParameter(name, text);
		return text;
	}

	/// <summary>Returns the value assigned to the specified key in an internal store of key-value pairs.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the value of the parameter named by <paramref name="key" />.</returns>
	/// <param name="key">The lookup key for the parameter.</param>
	public string GetParameter(string key)
	{
		if (!m_Parameters.Contains(key))
		{
			SPBackupRestoreParameter sPBackupRestoreParameter = null;
			switch (key)
			{
			case "SPNewServer":
				sPBackupRestoreParameter = GetParameterObject("SPServer");
				break;
			case "SPNewLocation":
				sPBackupRestoreParameter = GetParameterObject("SPLocation");
				break;
			case "SPNewName":
				sPBackupRestoreParameter = GetParameterObject("SPName");
				break;
			case "SPNewUserName":
				sPBackupRestoreParameter = GetParameterObject("SPUserName");
				break;
			}
			if (sPBackupRestoreParameter != null && !string.IsNullOrEmpty(sPBackupRestoreParameter.InputValue))
			{
				return sPBackupRestoreParameter.InputValue;
			}
			return string.Empty;
		}
		return m_Parameters[key].Value;
	}

	public SPBackupRestoreParameter GetParameterObject(string key)
	{
		if (!m_Parameters.Contains(key))
		{
			return null;
		}
		return m_Parameters[key];
	}

	internal bool GetParameterAsBool(string key, bool defaultValue)
	{
		bool result = defaultValue;
		string parameter = GetParameter(key);
		if (!string.IsNullOrEmpty(parameter))
		{
			try
			{
				result = bool.Parse(parameter);
			}
			catch (FormatException)
			{
			}
		}
		return result;
	}

	/// <summary>Assigns the specified password to the specified user.</summary>
	/// <param name="userName">The user.</param>
	/// <param name="password">The password for the user.</param>
	public void SetUserNamePassword(string userName, string password)
	{
		if (!string.IsNullOrEmpty(userName))
		{
			_ = IsReadOnly;
			IsReadOnly = false;
			SetInputValue("SPUserName", userName);
			SetParameter("SPNewPassword", password);
			_ = IsReadOnly;
		}
	}

	public void SetInputValue(string key, string inputValue)
	{
		if (!string.IsNullOrEmpty(key) || !string.IsNullOrEmpty(inputValue))
		{
			if (!m_Parameters.Contains(key))
			{
				m_Parameters.SetParameter(key, inputValue);
			}
			m_Parameters[key].InputValue = inputValue;
		}
	}

	/// <summary>Adds the specified key-value pair to an internal store of parameters. </summary>
	/// <param name="key">The parameter name, which servers as a lookup key.</param>
	/// <param name="value">The object assigned to the parameter as its value.</param>
	/// <exception cref="T:Microsoft.SharePoint.SPException">The <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreInformation" /> object is read only. (See Remarks for more information.)</exception>
	public void SetParameter(string key, object value)
	{
		if (!string.IsNullOrEmpty(key) && value != null)
		{
			if (!string.Equals(key, "SPDescription") && !string.Equals(key, "SPTypeName") && !string.Equals(key, "SPObjectGroup") && IsReadOnly)
			{
				throw new SPException(SPResource.GetString("SetParameterDenied"));
			}
			if (value is SPBackupRestoreParameter)
			{
				m_Parameters[key] = (SPBackupRestoreParameter)value;
			}
			else if (m_Parameters.Contains(key))
			{
				m_Parameters[key].Value = value.ToString();
			}
			else
			{
				m_Parameters[key] = new SPBackupRestoreParameter(key, value.ToString());
			}
		}
	}

	internal SPWebApplication FindRestoredWebApplication(Guid originalId)
	{
		SPBackupRestoreObject sPBackupRestoreObject = Self.Root.FindObject(originalId);
		if (sPBackupRestoreObject == null || !sPBackupRestoreObject.CanRestore || sPBackupRestoreObject.Information.IsFailure)
		{
			return null;
		}
		Guid empty = Guid.Empty;
		string parameter = sPBackupRestoreObject.Information.GetParameter("WebApplicationId");
		empty = ((!string.IsNullOrEmpty(parameter)) ? new Guid(parameter) : originalId);
		return (SPWebApplication)SPFarm.Local.GetObject(empty);
	}

	internal void BackupSPPersistedObjectState()
	{
		SPPersistedObject sPPersistedObject = Self.IBackupRestore as SPPersistedObject;
		if (!(sPPersistedObject == null))
		{
			string filename = GenerateFileMapping(string.Concat(Self.Id, "STATE.xml"));
			SaveXml(sPPersistedObject.GetStateXml(), filename);
		}
	}

	internal void LoadSPPersistedObjectState()
	{
		SPPersistedObject sPPersistedObject = Self.IBackupRestore as SPPersistedObject;
		if (!(sPPersistedObject == null))
		{
			string filename = ReverseFileMapping(string.Concat(Self.Id, "STATE.xml"));
			XmlDocument state = RetrieveXml(filename);
			long version = SPConstants.InvalidRowVersion;
			SPPersistedObject sPPersistedObject2 = null;
			if (SPFarm.Local != null && sPPersistedObject.Id != Guid.Empty)
			{
				sPPersistedObject2 = SPFarm.Local.GetObject(sPPersistedObject.Id);
			}
			if (sPPersistedObject2 != null)
			{
				version = sPPersistedObject2.Version;
			}
			else if (sPPersistedObject.DependencyIds != null)
			{
				sPPersistedObject.DependencyIds.Clear();
			}
			string text = sPPersistedObject.Name;
			if (text == null)
			{
				text = string.Empty;
			}
			sPPersistedObject.Initialize(SPConfigurationDatabase.Local, sPPersistedObject.Id, Parent.Id, text, SPObjectStatus.Online, version, state);
		}
	}

	internal void Log(DeploymentLogSeverity severity, string message)
	{
		m_BackupRestore.Log(severity, SPResource.GetString("BackupRestoreLogMessage", Self.Name, message));
	}

	internal void SaveXml(XmlDocument doc, string filename)
	{
		try
		{
			using (SecurityContext.RevertToSelf())
			{
				doc.Save(Location + filename);
			}
		}
		catch
		{
			throw;
		}
	}

	internal XmlDocument RetrieveXml(string filename)
	{
		XmlDocument xmlDocument = new XmlDocument();
		XmlTextReader xmlTextReader = null;
		try
		{
			using (SecurityContext.RevertToSelf())
			{
				string text = Location + filename;
				FileInfo fileInfo = new FileInfo(text);
				if (!fileInfo.Exists)
				{
					throw new SPException(SPResource.GetString("BackupFileNotFound", text));
				}
				try
				{
					xmlTextReader = new XmlTextReader(text);
					xmlDocument.Load(xmlTextReader);
					return xmlDocument;
				}
				finally
				{
					xmlTextReader?.Close();
				}
			}
		}
		catch
		{
			throw;
		}
	}
}
