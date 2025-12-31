namespace Microsoft.SharePoint.Deployment;

/// <summary>Allows you to specify the data type for values in the metadata dictionary.</summary>
public enum MetaInfoValueType
{
	/// <summary>String data type.</summary>
	String = 1,
	/// <summary>Integer data type.</summary>
	Integer,
	/// <summary>Date/time data type.</summary>
	Time,
	/// <summary>Array of string values.</summary>
	StringVector,
	/// <summary>Boolean data type.</summary>
	Boolean,
	/// <summary>Date/time data type.</summary>
	FileSystemTime,
	/// <summary>Array of integer values.</summary>
	IntegerVector,
	/// <summary>Double data type.</summary>
	Double,
	/// <summary>String data type.</summary>
	LongText,
	/// <summary>Ignored. Treat as an empty string.</summary>
	Empty
}
