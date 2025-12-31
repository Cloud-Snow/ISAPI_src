namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Defines the managed property data types supported in the Enterprise Search schema. </summary>
public enum ManagedDataType
{
	/// <summary>Specifies that the data type is unsupported.</summary>
	Unsupported,
	/// <summary>System.String</summary>
	Text,
	/// <summary>System.Int32</summary>
	Integer,
	/// <summary>System.Decimal</summary>
	Decimal,
	/// <summary>System.DateTime</summary>
	DateTime,
	/// <summary>System.Boolean</summary>
	YesNo,
	/// <summary>System.Byte</summary>
	Binary,
	Double
}
