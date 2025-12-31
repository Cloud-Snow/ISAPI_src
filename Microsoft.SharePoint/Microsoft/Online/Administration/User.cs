using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "User", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
[KnownType(typeof(UserExtended))]
internal class User : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private string[] AlternateEmailAddressesField;

	private bool? BlockCredentialField;

	private string CityField;

	private string CountryField;

	private string DepartmentField;

	private string DisplayNameField;

	private ValidationError[] ErrorsField;

	private string FaxField;

	private string FirstNameField;

	private string ImmutableIdField;

	private bool? IsBlackberryUserField;

	private bool? IsLicensedField;

	private DateTime? LastDirSyncTimeField;

	private string LastNameField;

	private bool? LicenseReconciliationNeededField;

	private UserLicense[] LicensesField;

	private string LiveIdField;

	private string MobilePhoneField;

	private Guid? ObjectIdField;

	private string OfficeField;

	private ProvisioningStatus OverallProvisioningStatusField;

	private bool? PasswordNeverExpiresField;

	private string PhoneNumberField;

	private string PostalCodeField;

	private string PreferredLanguageField;

	private DateTime? SoftDeletionTimestampField;

	private string StateField;

	private string StreetAddressField;

	private bool? StrongPasswordRequiredField;

	private string TitleField;

	private string UsageLocationField;

	private string UserPrincipalNameField;

	private ValidationStatus? ValidationStatusField;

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
	internal string[] AlternateEmailAddresses
	{
		get
		{
			return AlternateEmailAddressesField;
		}
		set
		{
			AlternateEmailAddressesField = value;
		}
	}

	[DataMember]
	internal bool? BlockCredential
	{
		get
		{
			return BlockCredentialField;
		}
		set
		{
			BlockCredentialField = value;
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
	internal string Department
	{
		get
		{
			return DepartmentField;
		}
		set
		{
			DepartmentField = value;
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
	internal ValidationError[] Errors
	{
		get
		{
			return ErrorsField;
		}
		set
		{
			ErrorsField = value;
		}
	}

	[DataMember]
	internal string Fax
	{
		get
		{
			return FaxField;
		}
		set
		{
			FaxField = value;
		}
	}

	[DataMember]
	internal string FirstName
	{
		get
		{
			return FirstNameField;
		}
		set
		{
			FirstNameField = value;
		}
	}

	[DataMember]
	internal string ImmutableId
	{
		get
		{
			return ImmutableIdField;
		}
		set
		{
			ImmutableIdField = value;
		}
	}

	[DataMember]
	internal bool? IsBlackberryUser
	{
		get
		{
			return IsBlackberryUserField;
		}
		set
		{
			IsBlackberryUserField = value;
		}
	}

	[DataMember]
	internal bool? IsLicensed
	{
		get
		{
			return IsLicensedField;
		}
		set
		{
			IsLicensedField = value;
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
	internal string LastName
	{
		get
		{
			return LastNameField;
		}
		set
		{
			LastNameField = value;
		}
	}

	[DataMember]
	internal bool? LicenseReconciliationNeeded
	{
		get
		{
			return LicenseReconciliationNeededField;
		}
		set
		{
			LicenseReconciliationNeededField = value;
		}
	}

	[DataMember]
	internal UserLicense[] Licenses
	{
		get
		{
			return LicensesField;
		}
		set
		{
			LicensesField = value;
		}
	}

	[DataMember]
	internal string LiveId
	{
		get
		{
			return LiveIdField;
		}
		set
		{
			LiveIdField = value;
		}
	}

	[DataMember]
	internal string MobilePhone
	{
		get
		{
			return MobilePhoneField;
		}
		set
		{
			MobilePhoneField = value;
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
	internal string Office
	{
		get
		{
			return OfficeField;
		}
		set
		{
			OfficeField = value;
		}
	}

	[DataMember]
	internal ProvisioningStatus OverallProvisioningStatus
	{
		get
		{
			return OverallProvisioningStatusField;
		}
		set
		{
			OverallProvisioningStatusField = value;
		}
	}

	[DataMember]
	internal bool? PasswordNeverExpires
	{
		get
		{
			return PasswordNeverExpiresField;
		}
		set
		{
			PasswordNeverExpiresField = value;
		}
	}

	[DataMember]
	internal string PhoneNumber
	{
		get
		{
			return PhoneNumberField;
		}
		set
		{
			PhoneNumberField = value;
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
	internal DateTime? SoftDeletionTimestamp
	{
		get
		{
			return SoftDeletionTimestampField;
		}
		set
		{
			SoftDeletionTimestampField = value;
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
	internal string StreetAddress
	{
		get
		{
			return StreetAddressField;
		}
		set
		{
			StreetAddressField = value;
		}
	}

	[DataMember]
	internal bool? StrongPasswordRequired
	{
		get
		{
			return StrongPasswordRequiredField;
		}
		set
		{
			StrongPasswordRequiredField = value;
		}
	}

	[DataMember]
	internal string Title
	{
		get
		{
			return TitleField;
		}
		set
		{
			TitleField = value;
		}
	}

	[DataMember]
	internal string UsageLocation
	{
		get
		{
			return UsageLocationField;
		}
		set
		{
			UsageLocationField = value;
		}
	}

	[DataMember]
	internal string UserPrincipalName
	{
		get
		{
			return UserPrincipalNameField;
		}
		set
		{
			UserPrincipalNameField = value;
		}
	}

	[DataMember]
	internal ValidationStatus? ValidationStatus
	{
		get
		{
			return ValidationStatusField;
		}
		set
		{
			ValidationStatusField = value;
		}
	}
}
