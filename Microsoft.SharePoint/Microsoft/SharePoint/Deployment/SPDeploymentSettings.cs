using System;
using System.Collections;
using System.IO;
using System.Security.Permissions;
using System.Xml.Serialization;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Deployment;

/// <summary>Represents the base class for the collection of settings used for importing and exporting content between Windows SharePoint Services Web sites. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlType("DeploymentSettings")]
public abstract class SPDeploymentSettings
{
	/// <summary>Contains the file extension "cmp".</summary>
	public const string FileExtension = ".cmp";

	private ArrayList m_dataFiles;

	private Uri m_siteUrl;

	private string m_fileLocation = string.Empty;

	private string m_azureContainerSourceUri = string.Empty;

	private string m_azureContainerManifestUri = string.Empty;

	private string m_azureQueueReportUri = string.Empty;

	private IngestionTaskKey m_ingestionTaskKey;

	private string m_azureQueueDebugUri = string.Empty;

	private AzureHelperObj m_azureHelper;

	private Guid m_jobId;

	private string m_baseFileName = string.Empty;

	private SPIncludeSecurity m_includeSecurity;

	private bool m_CommandLineVerbose;

	private DeploymentLogger m_Logger;

	private bool m_fileCompression = true;

	private bool m_WarnOnUsingLastMajor;

	private bool m_AllowApps;

	internal ArrayList InternalDataFiles
	{
		get
		{
			if (m_dataFiles == null)
			{
				m_dataFiles = new ArrayList(1);
			}
			return m_dataFiles;
		}
	}

	internal DeploymentLogger Logger
	{
		get
		{
			if (m_Logger == null)
			{
				m_Logger = new DeploymentLogger();
			}
			return m_Logger;
		}
	}

	/// <summary>Gets or sets a value that determines whether output is written to a command line console.</summary>
	/// <returns>true to direct output to the command line; otherwise, false. The default is false. </returns>
	[XmlIgnore]
	public bool CommandLineVerbose
	{
		get
		{
			return m_CommandLineVerbose;
		}
		set
		{
			m_CommandLineVerbose = value;
			Logger.WriteToConsole = CommandLineVerbose;
		}
	}

	[XmlIgnore]
	internal bool WarnOnUsingLastMajor
	{
		get
		{
			return m_WarnOnUsingLastMajor;
		}
		set
		{
			m_WarnOnUsingLastMajor = value;
		}
	}

	/// <summary>Gets or sets the absolute URL of a source or destination Web site. </summary>
	/// <returns>A string containing the URL. </returns>
	[XmlAttribute(AttributeName = "SiteUrl", DataType = "string")]
	public string SiteUrl
	{
		get
		{
			if (!(m_siteUrl == null))
			{
				return m_siteUrl.ToString();
			}
			return string.Empty;
		}
		set
		{
			m_siteUrl = new Uri(value);
		}
	}

	/// <summary>Gets or sets the directory location where content migration packages are placed. </summary>
	/// <returns>A string containing the directory path. </returns>
	[XmlAttribute(AttributeName = "FileLocation")]
	public string FileLocation
	{
		get
		{
			return m_fileLocation;
		}
		set
		{
			m_fileLocation = value;
		}
	}

	[XmlAttribute(AttributeName = "AzureContainerSourceUri")]
	public string AzureContainerSourceUri
	{
		get
		{
			return m_azureContainerSourceUri;
		}
		set
		{
			m_azureContainerSourceUri = value;
		}
	}

	[XmlAttribute(AttributeName = "AzureContainerManifestUri")]
	public string AzureContainerManifestUri
	{
		get
		{
			return m_azureContainerManifestUri;
		}
		set
		{
			m_azureContainerManifestUri = value;
		}
	}

	[XmlIgnore]
	public string AzureQueueReportUri
	{
		get
		{
			return m_azureQueueReportUri;
		}
		set
		{
			m_azureQueueReportUri = value;
		}
	}

	[XmlIgnore]
	public IngestionTaskKey IngestionTaskKey
	{
		get
		{
			return m_ingestionTaskKey;
		}
		set
		{
			m_ingestionTaskKey = value;
		}
	}

	[XmlIgnore]
	public string AzureQueueDebugUri
	{
		get
		{
			return m_azureQueueDebugUri;
		}
		set
		{
			m_azureQueueDebugUri = value;
		}
	}

	[XmlAttribute(AttributeName = "UseBlob")]
	public BlobType UseBlob
	{
		get
		{
			if (m_azureContainerManifestUri != string.Empty)
			{
				return BlobType.Blob;
			}
			return BlobType.None;
		}
	}

	[XmlIgnore]
	internal AzureHelperObj AzureHelper
	{
		get
		{
			return m_azureHelper;
		}
		set
		{
			m_azureHelper = value;
		}
	}

	[XmlIgnore]
	internal Guid JobId
	{
		get
		{
			return m_jobId;
		}
		set
		{
			m_jobId = value;
		}
	}

	[XmlIgnore]
	internal Guid SiteId { get; set; }

	[XmlIgnore]
	internal SPWorkItem MigrationJobWorkItem { get; set; }

	[XmlIgnore]
	internal bool InRetryMode { get; set; }

	[XmlIgnore]
	internal Guid LastObjectId { get; set; }

	[XmlIgnore]
	internal int LastObjectRetryCount { get; set; }

	[XmlIgnore]
	internal int TotalJobRetryCount { get; set; }

	[XmlIgnore]
	internal string LastManifestContentMD5 { get; set; }

	[XmlIgnore]
	internal string LastManifestFileName { get; set; }

	[XmlIgnore]
	internal uint CheckpointUpdateIntervalInSec { get; set; }

	/// <summary>Gets or sets the base file name used when creating content migration packages.</summary>
	/// <returns>Returns a string representing the base file name.</returns>
	[XmlAttribute(AttributeName = "BaseFileName")]
	public string BaseFileName
	{
		get
		{
			return m_baseFileName;
		}
		set
		{
			if (!string.IsNullOrEmpty(value))
			{
				if (this is SPExportSettings && !value.EndsWith(".cmp") && !value.Contains("."))
				{
					value += ".cmp";
				}
				Path.GetFullPath(value);
				m_baseFileName = value;
				if (m_dataFiles == null)
				{
					m_dataFiles = new ArrayList(1);
				}
				else
				{
					m_dataFiles.Clear();
				}
				m_dataFiles.Add(m_baseFileName);
			}
		}
	}

	/// <summary>Gets or sets a value that determines whether site security groups and the group membership information is exported or imported.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Deployment.SPIncludeSecurity" /> value. </returns>
	[XmlAttribute(AttributeName = "IncludeSecurity")]
	public SPIncludeSecurity IncludeSecurity
	{
		get
		{
			return m_includeSecurity;
		}
		set
		{
			if (value < SPIncludeSecurity.None || value > SPIncludeSecurity.All)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_includeSecurity = value;
		}
	}

	/// <summary>Gets or sets a value specifying the full path to the content migration log file.</summary>
	/// <returns>A string containing the file path. The default is a null string. </returns>
	[XmlIgnore]
	public string LogFilePath
	{
		get
		{
			return Logger.LogFullPathAndFileName;
		}
		set
		{
			Logger.LogFullPathAndFileName = value;
			Logger.WriteToDisk = !string.IsNullOrEmpty(value);
		}
	}

	[XmlIgnore]
	public string ErrorLogFilePath
	{
		get
		{
			return Logger.ErrorLogFullPathAndFileName;
		}
		set
		{
			Logger.ErrorLogFullPathAndFileName = value;
		}
	}

	[XmlIgnore]
	public string WarningLogFilePath
	{
		get
		{
			return Logger.WarningLogFullPathAndFileName;
		}
		set
		{
			Logger.WarningLogFullPathAndFileName = value;
		}
	}

	[XmlIgnore]
	public string AppLogFilePath
	{
		get
		{
			return Logger.AppLogFullPathAndFileName;
		}
		set
		{
			if (value != null && !Path.IsPathRooted(value))
			{
				throw new SPException(SPResource.GetString("ValueMustBeAbsolutePath"));
			}
			Logger.AppLogFullPathAndFileName = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the content migration package is compressed using the CAB compression protocol.</summary>
	/// <returns>true to compress the content migration package using CAB; otherwise, false. The default is true. </returns>
	[XmlIgnore]
	public bool FileCompression
	{
		get
		{
			return m_fileCompression;
		}
		set
		{
			m_fileCompression = value;
		}
	}

	/// <summary>Gets or sets a value indicating whether to stop the import or export operation if a warning occurs. </summary>
	/// <returns>true to stop execution for warnings; otherwise, false. The default is false.</returns>
	[XmlIgnore]
	public bool HaltOnWarning
	{
		get
		{
			return Logger.HaltOnWarning;
		}
		set
		{
			Logger.HaltOnWarning = value;
		}
	}

	/// <summary>Gets or sets a value indicating whether to stop the import or export for a non-fatal error. </summary>
	/// <returns>true to stop execution for non-fatal errors; otherwise, false. The default is false. </returns>
	[XmlIgnore]
	public bool HaltOnNonfatalError
	{
		get
		{
			return Logger.HaltOnNonfatalError;
		}
		set
		{
			Logger.HaltOnNonfatalError = value;
		}
	}

	internal bool AllowApps
	{
		get
		{
			return m_AllowApps;
		}
		set
		{
			m_AllowApps = value;
		}
	}

	/// <summary>Initializes an instance of the <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentSettings" /> class. </summary>
	protected SPDeploymentSettings()
	{
	}

	/// <summary>Initializes an instance of the <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentSettings" /> class. </summary>
	/// <param name="siteUrl">The absolute URL for the site containing the content that is being imported or exported.</param>
	/// <param name="fileLocation">The path to the directory where content migration packages are located.</param>
	/// <param name="fileCompression">true to compress the content migration package; otherwise, false. The default is true.</param>
	/// <param name="baseFileName">The base file name to use for content migration packages. </param>
	protected SPDeploymentSettings(Uri siteUrl, string fileLocation, bool fileCompression, string baseFileName)
	{
		FileLocation = fileLocation;
		FileCompression = fileCompression;
		BaseFileName = baseFileName;
		m_siteUrl = siteUrl;
	}

	/// <summary>Checks deployment settings to make sure that they are valid and they don't conflict with each other.</summary>
	public virtual void Validate()
	{
		if (m_siteUrl == null)
		{
			throw new SPException(SPResource.GetString("InvalidDeploymentSetting", "SiteUrl"));
		}
		if (string.IsNullOrEmpty(m_baseFileName) && m_fileCompression)
		{
			throw new SPException(SPResource.GetString("InvalidDeploymentSetting", "BaseFileName"));
		}
	}
}
