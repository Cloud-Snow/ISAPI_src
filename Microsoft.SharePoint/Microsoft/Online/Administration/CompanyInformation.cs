using System;
using System.CodeDom.Compiler;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.Serialization;
using System.Xml;

namespace Microsoft.Online.Administration;

[DataContract(Name = "CompanyInformation", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class CompanyInformation : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private string[] AuthorizedServiceInstancesField;

	private AuthorizedService[] AuthorizedServicesField;

	private string CityField;

	private CompanyType CompanyTypeField;

	private string CountryField;

	private string CountryLetterCodeField;

	private bool? DapEnabledField;

	private bool? DirectorySynchronizationEnabledField;

	private DirSyncStatus DirectorySynchronizationStatusField;

	private string DisplayNameField;

	private string InitialDomainField;

	private DateTime? LastDirSyncTimeField;

	private string[] MarketingNotificationEmailsField;

	private Guid? ObjectIdField;

	private XmlElement PortalSettingsField;

	private string PostalCodeField;

	private string PreferredLanguageField;

	private bool SelfServePasswordResetEnabledField;

	private ServiceInformation[] ServiceInformationField;

	private ServiceInstanceInformation[] ServiceInstanceInformationField;

	private string StateField;

	private string StreetField;

	private string[] TechnicalNotificationEmailsField;

	private string TelephoneNumberField;

	private Dictionary<string, string> UIExtensibilityUrisField;

	public ExtensionDataObject ExtensionData
	{
		get
		{
			return extensionDataField;
		}
		set
		{
			extensionDataField = value;
		}
	}

	[DataMember]
	internal string[] AuthorizedServiceInstances
	{
		get
		{
			return AuthorizedServiceInstancesField;
		}
		set
		{
			AuthorizedServiceInstancesField = value;
		}
	}

	[DataMember]
	internal AuthorizedService[] AuthorizedServices
	{
		get
		{
			return AuthorizedServicesField;
		}
		set
		{
			AuthorizedServicesField = value;
		}
	}

	[DataMember]
	internal string City
	{
		get
		{
			return CityField;
		}
		set
		{
			CityField = value;
		}
	}

	[DataMember]
	internal CompanyType CompanyType
	{
		get
		{
			return CompanyTypeField;
		}
		set
		{
			CompanyTypeField = value;
		}
	}

	[DataMember]
	internal string Country
	{
		get
		{
			return CountryField;
		}
		set
		{
			CountryField = value;
		}
	}

	[DataMember]
	internal string CountryLetterCode
	{
		get
		{
			return CountryLetterCodeField;
		}
		set
		{
			CountryLetterCodeField = value;
		}
	}

	[DataMember]
	internal bool? DapEnabled
	{
		get
		{
			return DapEnabledField;
		}
		set
		{
			DapEnabledField = value;
		}
	}

	[DataMember]
	internal bool? DirectorySynchronizationEnabled
	{
		get
		{
			return DirectorySynchronizationEnabledField;
		}
		set
		{
			DirectorySynchronizationEnabledField = value;
		}
	}

	[DataMember]
	internal DirSyncStatus DirectorySynchronizationStatus
	{
		get
		{
			return DirectorySynchronizationStatusField;
		}
		set
		{
			DirectorySynchronizationStatusField = value;
		}
	}

	[DataMember]
	internal string DisplayName
	{
		get
		{
			return DisplayNameField;
		}
		set
		{
			DisplayNameField = value;
		}
	}

	[DataMember]
	internal string InitialDomain
	{
		get
		{
			return InitialDomainField;
		}
		set
		{
			InitialDomainField = value;
		}
	}

	[DataMember]
	internal DateTime? LastDirSyncTime
	{
		get
		{
			return LastDirSyncTimeField;
		}
		set
		{
			LastDirSyncTimeField = value;
		}
	}

	[DataMember]
	internal string[] MarketingNotificationEmails
	{
		get
		{
			return MarketingNotificationEmailsField;
		}
		set
		{
			MarketingNotificationEmailsField = value;
		}
	}

	[DataMember]
	internal Guid? ObjectId
	{
		get
		{
			return ObjectIdField;
		}
		set
		{
			ObjectIdField = value;
		}
	}

	[DataMember]
	internal XmlElement PortalSettings
	{
		get
		{
			return PortalSettingsField;
		}
		set
		{
			PortalSettingsField = value;
		}
	}

	[DataMember]
	internal string PostalCode
	{
		get
		{
			return PostalCodeField;
		}
		set
		{
			PostalCodeField = value;
		}
	}

	[DataMember]
	internal string PreferredLanguage
	{
		get
		{
			return PreferredLanguageField;
		}
		set
		{
			PreferredLanguageField = value;
		}
	}

	[DataMember]
	internal bool SelfServePasswordResetEnabled
	{
		get
		{
			return SelfServePasswordResetEnabledField;
		}
		set
		{
			SelfServePasswordResetEnabledField = value;
		}
	}

	[DataMember]
	internal ServiceInformation[] ServiceInformation
	{
		get
		{
			return ServiceInformationField;
		}
		set
		{
			ServiceInformationField = value;
		}
	}

	[DataMember]
	internal ServiceInstanceInformation[] ServiceInstanceInformation
	{
		get
		{
			return ServiceInstanceInformationField;
		}
		set
		{
			ServiceInstanceInformationField = value;
		}
	}

	[DataMember]
	internal string State
	{
		get
		{
			return StateField;
		}
		set
		{
			StateField = value;
		}
	}

	[DataMember]
	internal string Street
	{
		get
		{
			return StreetField;
		}
		set
		{
			StreetField = value;
		}
	}

	[DataMember]
	internal string[] TechnicalNotificationEmails
	{
		get
		{
			return TechnicalNotificationEmailsField;
		}
		set
		{
			TechnicalNotificationEmailsField = value;
		}
	}

	[DataMember]
	internal string TelephoneNumber
	{
		get
		{
			return TelephoneNumberField;
		}
		set
		{
			TelephoneNumberField = value;
		}
	}

	[DataMember]
	internal Dictionary<string, string> UIExtensibilityUris
	{
		get
		{
			return UIExtensibilityUrisField;
		}
		set
		{
			UIExtensibilityUrisField = value;
		}
	}
}
