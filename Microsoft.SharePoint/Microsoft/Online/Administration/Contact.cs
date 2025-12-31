using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "Contact", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class Contact : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private string CityField;

	private string CompanyNameField;

	private string CountryField;

	private string DepartmentField;

	private string DisplayNameField;

	private string EmailAddressField;

	private ValidationError[] ErrorsField;

	private string FaxField;

	private string FirstNameField;

	private DateTime? LastDirSyncTimeField;

	private string LastNameField;

	private string MobilePhoneField;

	private Guid? ObjectIdField;

	private string OfficeField;

	private string PhoneNumberField;

	private string PostalCodeField;

	private string StateField;

	private string StreetAddressField;

	private string TitleField;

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
	internal string CompanyName
	{
		get
		{
			return CompanyNameField;
		}
		set
		{
			CompanyNameField = value;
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
	internal string EmailAddress
	{
		get
		{
			return EmailAddressField;
		}
		set
		{
			EmailAddressField = value;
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
