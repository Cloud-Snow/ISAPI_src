using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;
using System.Xml.Serialization;

namespace Microsoft.Online.ServiceExtensions.ExtensibilitySchema;

[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("xsd", "4.0.30319.1")]
[Serializable]
[XmlRoot(Namespace = "http://schemas.microsoft.com/online/serviceextensions/2009/08/ExtensibilitySchema.xsd", IsNullable = false)]
[XmlType(AnonymousType = true, Namespace = "http://schemas.microsoft.com/online/serviceextensions/2009/08/ExtensibilitySchema.xsd")]
public class ServiceExtension
{
	private string serviceIdField;

	private string serviceInstancePrefixField;

	private string shortNameField;

	private string displayNameField;

	private ServiceDescriptionType[] serviceDescriptionsField;

	private ServiceParameterCollectionType serviceParametersField;

	private ServiceLinkCollectionType serviceLinksField;

	private AdminTaskCollectionType adminTasksField;

	private HealthItemCollectionType healthItemsField;

	private DNSRecordCollectionType dNSRecordsField;

	private UsageMeterCollectionType usageMetersField;

	private LaunchLinksCollectionType launchLinksField;

	private ObjectLinksCollectionType objectLinksField;

	private ShellIWLinksDataType shellIWLinksField;

	private ServiceManagementDataType serviceManagementDataField;

	private AddonServicesType addonServicesField;

	private PropertySheetDataType propertySheetsField;

	private ReportCollectionType reportsField;

	private ServiceSettingCollectionDataType serviceSettingsField;

	private AdminDownloadSettingsDataType[] adminDownloadSettingsField;

	public string ServiceId
	{
		get
		{
			return serviceIdField;
		}
		set
		{
			serviceIdField = value;
		}
	}

	public string ServiceInstancePrefix
	{
		get
		{
			return serviceInstancePrefixField;
		}
		set
		{
			serviceInstancePrefixField = value;
		}
	}

	public string ShortName
	{
		get
		{
			return shortNameField;
		}
		set
		{
			shortNameField = value;
		}
	}

	public string DisplayName
	{
		get
		{
			return displayNameField;
		}
		set
		{
			displayNameField = value;
		}
	}

	[XmlArrayItem("ServiceDescription", IsNullable = false)]
	public ServiceDescriptionType[] ServiceDescriptions
	{
		get
		{
			return serviceDescriptionsField;
		}
		set
		{
			serviceDescriptionsField = value;
		}
	}

	public ServiceParameterCollectionType ServiceParameters
	{
		get
		{
			return serviceParametersField;
		}
		set
		{
			serviceParametersField = value;
		}
	}

	public ServiceLinkCollectionType ServiceLinks
	{
		get
		{
			return serviceLinksField;
		}
		set
		{
			serviceLinksField = value;
		}
	}

	public AdminTaskCollectionType AdminTasks
	{
		get
		{
			return adminTasksField;
		}
		set
		{
			adminTasksField = value;
		}
	}

	public HealthItemCollectionType HealthItems
	{
		get
		{
			return healthItemsField;
		}
		set
		{
			healthItemsField = value;
		}
	}

	public DNSRecordCollectionType DNSRecords
	{
		get
		{
			return dNSRecordsField;
		}
		set
		{
			dNSRecordsField = value;
		}
	}

	public UsageMeterCollectionType UsageMeters
	{
		get
		{
			return usageMetersField;
		}
		set
		{
			usageMetersField = value;
		}
	}

	public LaunchLinksCollectionType LaunchLinks
	{
		get
		{
			return launchLinksField;
		}
		set
		{
			launchLinksField = value;
		}
	}

	public ObjectLinksCollectionType ObjectLinks
	{
		get
		{
			return objectLinksField;
		}
		set
		{
			objectLinksField = value;
		}
	}

	public ShellIWLinksDataType ShellIWLinks
	{
		get
		{
			return shellIWLinksField;
		}
		set
		{
			shellIWLinksField = value;
		}
	}

	public ServiceManagementDataType ServiceManagementData
	{
		get
		{
			return serviceManagementDataField;
		}
		set
		{
			serviceManagementDataField = value;
		}
	}

	public AddonServicesType AddonServices
	{
		get
		{
			return addonServicesField;
		}
		set
		{
			addonServicesField = value;
		}
	}

	public PropertySheetDataType PropertySheets
	{
		get
		{
			return propertySheetsField;
		}
		set
		{
			propertySheetsField = value;
		}
	}

	public ReportCollectionType Reports
	{
		get
		{
			return reportsField;
		}
		set
		{
			reportsField = value;
		}
	}

	public ServiceSettingCollectionDataType ServiceSettings
	{
		get
		{
			return serviceSettingsField;
		}
		set
		{
			serviceSettingsField = value;
		}
	}

	[XmlElement("AdminDownloadSettings")]
	public AdminDownloadSettingsDataType[] AdminDownloadSettings
	{
		get
		{
			return adminDownloadSettingsField;
		}
		set
		{
			adminDownloadSettingsField = value;
		}
	}
}
