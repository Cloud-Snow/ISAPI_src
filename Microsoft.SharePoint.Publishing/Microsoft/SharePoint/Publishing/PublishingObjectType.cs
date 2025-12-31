namespace Microsoft.SharePoint.Publishing;

/// <summary>Provides enumeration constants that specify <see cref="N:Microsoft.SharePoint.Publishing" /> object types.</summary>
public enum PublishingObjectType
{
	/// <summary>Enumeration constant for ListItem.</summary>
	ListItem = 1,
	/// <summary>Represents the enumeration constant for File.</summary>
	File = 2,
	/// <summary>Specifies the enumeration constant for AccessDenied.</summary>
	AccessDenied = 252,
	/// <summary>Represents the enumeration constant for FileNotFound.</summary>
	FileNotFound = 253,
	/// <summary>Specifies an unrecoverable failure.</summary>
	UnrecoverableFailure = 254,
	/// <summary>Enumeration constant for Undefined.</summary>
	Undefined = 255
}
