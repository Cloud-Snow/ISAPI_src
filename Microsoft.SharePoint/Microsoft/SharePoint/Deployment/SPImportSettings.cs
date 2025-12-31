using System;
using System.Security.Permissions;
using System.Xml.Serialization;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Deployment;

/// <summary>Contains the settings that are used for importing content from a content migration package.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlType("ImportSettings")]
public sealed class SPImportSettings : SPDeploymentSettings
{
	private Guid m_webID = Guid.Empty;

	private string m_webUrl;

	private bool m_retainObjectIdentity;

	private bool m_ignoreWebParts;

	private SPUpdateVersions m_updateVersions = SPUpdateVersions.Append;

	private SPImportUserInfoDateTimeOption m_userOption;

	private SPIncludeUserCustomAction m_includeUserCustomAction = SPIncludeUserCustomAction.All;

	private bool m_suppressAfterEvents;

	private bool m_activateSolutions;

	private bool m_skipContentTypeMetaDataNameUpdate;

	private bool m_isTrusted;

	private bool m_useConstrainedXSDValidation;

	private bool m_useSecurityMappingDirectly;

	private Guid m_subscriptionId = Guid.Empty;

	private Guid m_dbId = Guid.Empty;

	/// <summary>Gets or sets the GUID for the destination Web site.</summary>
	/// <returns>A GUID. </returns>
	[XmlAttribute(AttributeName = "WebId")]
	public Guid WebId
	{
		get
		{
			return m_webID;
		}
		set
		{
			if (value == Guid.Empty)
			{
				throw new ArgumentNullException("value");
			}
			m_webID = value;
		}
	}

	/// <summary>Gets or sets the URL of the destination Web site.</summary>
	/// <returns>A string containing the URL.</returns>
	[XmlAttribute(AttributeName = "WebUrl", DataType = "string")]
	public string WebUrl
	{
		get
		{
			return m_webUrl;
		}
		set
		{
			if (!string.IsNullOrEmpty(value))
			{
				if (value.StartsWith("http"))
				{
					value = SPUtilityInternal.GetServerRelUrlFromFullUrl(value);
				}
				if (!value.EndsWith("/"))
				{
					value += "/";
				}
				if (!SPUtility.StsStartsWith(value, "/"))
				{
					value = "/" + value;
				}
			}
			m_webUrl = value;
		}
	}

	/// <summary>Gets or sets a value that specifies whether identifier GUIDs are retained when the content is imported into the destination location. </summary>
	/// <returns>true to retain GUIDs; otherwise, false. The default is false. </returns>
	[XmlAttribute(AttributeName = "RetainObjectIdentity")]
	public bool RetainObjectIdentity
	{
		get
		{
			return m_retainObjectIdentity;
		}
		set
		{
			m_retainObjectIdentity = value;
		}
	}

	public SPIncludeUserCustomAction IncludeUserCustomAction
	{
		get
		{
			return m_includeUserCustomAction;
		}
		set
		{
			m_includeUserCustomAction = value;
		}
	}

	/// <summary>Gets or sets a value that specifies whether the import operation ignores Web Parts associated with a file. Set to true to disable importing Web Parts; the default value is false.</summary>
	/// <returns>true if importing Web parts for a file is disabled; otherwise, returns false.The default value is false.</returns>
	[XmlAttribute(AttributeName = "IgnoreWebParts")]
	public bool IgnoreWebParts
	{
		get
		{
			return m_ignoreWebParts;
		}
		set
		{
			m_ignoreWebParts = value;
		}
	}

	/// <summary>Gets or sets a value indicating how versioning is managed in the destination location. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Deployment.SPUpdateVersions" /> value. </returns>
	[XmlAttribute(AttributeName = "UpdateVersions")]
	public SPUpdateVersions UpdateVersions
	{
		get
		{
			return m_updateVersions;
		}
		set
		{
			m_updateVersions = value;
		}
	}

	/// <summary>Gets or sets a value that specifies the level of user information that is retained when content is imported. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Deployment.SPImportUserInfoDateTimeOption" /> value. </returns>
	[XmlAttribute(AttributeName = "UserInfoDateTime")]
	public SPImportUserInfoDateTimeOption UserInfoDateTime
	{
		get
		{
			return m_userOption;
		}
		set
		{
			m_userOption = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that directs whether to disable the firing of After events when creating or modifying files or list items.</summary>
	/// <returns>true if the firing of After events is disabled; otherwise, returns false.The default value is false.</returns>
	[XmlAttribute(AttributeName = "SuppressAfterEvents")]
	public bool SuppressAfterEvents
	{
		get
		{
			return m_suppressAfterEvents;
		}
		set
		{
			m_suppressAfterEvents = value;
		}
	}

	[XmlAttribute(AttributeName = "ActivateSolutions")]
	public bool ActivateSolutions
	{
		get
		{
			return m_activateSolutions;
		}
		set
		{
			m_activateSolutions = value;
		}
	}

	[XmlAttribute(AttributeName = "SkipContentTypeMetaDataNameUpdate")]
	public bool SkipContentTypeMetaDataNameUpdate
	{
		get
		{
			return m_skipContentTypeMetaDataNameUpdate;
		}
		set
		{
			m_skipContentTypeMetaDataNameUpdate = value;
		}
	}

	internal bool IsMigrationJob
	{
		get
		{
			_ = base.JobId;
			if (!base.JobId.Equals(Guid.Empty))
			{
				return base.UseBlob != BlobType.None;
			}
			return false;
		}
	}

	internal bool IsTrusted => m_isTrusted;

	internal bool UseConstrainedXSDValidation
	{
		get
		{
			return m_useConstrainedXSDValidation;
		}
		set
		{
			m_useConstrainedXSDValidation = value;
		}
	}

	internal bool UseSecurityMappingDirectly
	{
		get
		{
			return m_useSecurityMappingDirectly;
		}
		set
		{
			m_useSecurityMappingDirectly = value;
		}
	}

	[XmlAttribute(AttributeName = "PreserveDeletedUserMetadataReferences")]
	public bool PreserveDeletedUserMetadataReferences { get; set; }

	internal Guid SubscriptionId
	{
		get
		{
			return m_subscriptionId;
		}
		set
		{
			m_subscriptionId = value;
		}
	}

	internal Guid DbId
	{
		get
		{
			return m_dbId;
		}
		set
		{
			m_dbId = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Deployment.SPImportSettings" /> class.</summary>
	public SPImportSettings()
	{
		InitTrusted();
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Deployment.SPImportSettings" /> class, including the URL for the destination Web site, the directory containing the content migration package, and the base file name of the content migration package.</summary>
	/// <param name="sourceSiteUrl">The URL for the destination Web site.</param>
	/// <param name="dataFileLocation">The path to the directory where the content migration package is located.</param>
	/// <param name="baseDataFileName">The base file name of the content migration package.</param>
	public SPImportSettings(Uri sourceSiteUrl, string dataFileLocation, string baseDataFileName)
		: base(sourceSiteUrl, dataFileLocation, fileCompression: true, baseDataFileName)
	{
		InitTrusted();
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Deployment.SPImportSettings" /> class, including the URL for the destination Web site and the location of the content migration package.</summary>
	/// <param name="sourceSiteUrl">The URL for the destination Web site.</param>
	/// <param name="dataFileLocation">The path to the directory where the content migration package is located.</param>
	public SPImportSettings(Uri sourceSiteUrl, string dataFileLocation)
		: base(sourceSiteUrl, dataFileLocation, fileCompression: false, null)
	{
		InitTrusted();
	}

	private void InitTrusted()
	{
		m_isTrusted = SPFarm.Local.CurrentUserIsAdministrator(allowContentApplicationAccess: true);
	}

	internal bool Validate(SPExportSettings exportSettings)
	{
		bool flag = false;
		string text = null;
		if (base.WarnOnUsingLastMajor && exportSettings.IncludeVersions == SPIncludeVersions.LastMajor)
		{
			flag = true;
			text = SPResource.GetString("ExportingOnlyLastMajor");
			base.Logger.Log(DeploymentLogSeverity.Warning, text);
		}
		if (exportSettings.IncludeSecurity < base.IncludeSecurity)
		{
			base.IncludeSecurity = exportSettings.IncludeSecurity;
			flag = true;
			text = SPResource.GetString("SecuritySettingDifferentOnImport");
			base.Logger.Log(DeploymentLogSeverity.Warning, text);
		}
		if (base.IncludeSecurity == SPIncludeSecurity.All && UserInfoDateTime != SPImportUserInfoDateTimeOption.ImportAll)
		{
			flag = true;
			text = SPResource.GetString("UserSettingDifferentOnImport");
			base.Logger.Log(DeploymentLogSeverity.Warning, text);
		}
		if (flag && base.HaltOnWarning)
		{
			throw new SPException(text);
		}
		return true;
	}
}
