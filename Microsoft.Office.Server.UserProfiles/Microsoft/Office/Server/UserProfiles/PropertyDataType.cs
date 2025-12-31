using System;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the definition for the data types of a profile property.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PropertyDataType
{
	internal enum StorageTypes
	{
		Simple,
		Text,
		BLOB,
		Picture
	}

	/// <summary>Specifies big integer as the data type of a property used for a user profile.</summary>
	public const string BigInteger = "big integer";

	/// <summary>Specifies binary as the data type of a property used for a user profile.</summary>
	public const string Binary = "binary";

	/// <summary>Specifies a Boolean value as the data type of a property used for a user profile.</summary>
	public const string Boolean = "boolean";

	/// <summary>Specifies the date for a property used for a user profile.</summary>
	public const string Date = "date";

	/// <summary>Specifies a date without year for a property used for a user profile.</summary>
	public const string DateNoYear = "datenoyear";

	/// <summary>Specifies DateTime as the data type of a property used for a user profile.</summary>
	public const string DateTime = "date time";

	/// <summary>Specifies the e-mail address of the user for the user profile.</summary>
	public const string Email = "Email";

	/// <summary>Specifies float as the data type of a property used for a user profile.</summary>
	public const string Float = "float";

	/// <summary>Specifies the globally unique identifier (GUID) of a property used for a user profile.</summary>
	public const string Guid = "unique identifier";

	/// <summary>Specifies HTML format as the data type of a property used for a user profile.</summary>
	public const string HTML = "HTML";

	/// <summary>Specifies integer as the data type of a property used for a user profile.</summary>
	public const string Integer = "integer";

	/// <summary>Specifies that the data type of a property used for a user profile refers to the user name of a person.</summary>
	public const string Person = "Person";

	/// <summary>Specifies string as the data type of a property used for a user profile.</summary>
	public const string String = "string";

	/// <summary>Specifies the URL of a property used for a user profile. </summary>
	public const string URL = "URL";

	public const string TimeZone = "timezone";

	public const string StringSingleValue = "string (Single Value)";

	public const string StringMultiValue = "string (Multi Value)";

	internal const string strDefaultTypeName = "string (Single Value)";

	internal const byte BLOBTYPE_NONE = 0;

	internal const byte BLOBTYPE_VARBINARY = 1;

	internal const byte BLOBTYPE_NTEXT = 2;

	internal const byte BLOBTYPE_BLOB = 3;

	internal const byte BLOBTYPE_PICTURE = byte.MaxValue;

	internal const byte BLOBTYPE_SEPARATOR = 100;

	/// <summary>Specifies the name of the data type used as a property for a user profile.</summary>
	public string Name;

	/// <summary>Specifies the display name of the user for the user profile.</summary>
	public string DisplayName;

	/// <summary>Specifies the maximum allowed character count for the value of a property used for a user profile.</summary>
	public int MaxCharCount;

	/// <summary>Specifies a Boolean value indicating whether the data type of a property used for a user profile is in HTML format.</summary>
	public bool IsHTML;

	/// <summary>Specifies a Boolean value indicating whether the data type of a property used for a user profile is in e-mail format.</summary>
	public bool IsEmail;

	/// <summary>Specifies a Boolean value indicating whether the data type of a property used for a user profile refers to a URL.</summary>
	public bool IsURL;

	/// <summary>Specifies a Boolean value indicating whether the data type of a property used for a user profile refers to the user name of a person.</summary>
	public bool IsPerson;

	/// <summary>Specifies whether the value of a property used for a user profile allows multiple values.</summary>
	public bool AllowMultiValue;

	internal bool AllowTaxonomic;

	internal bool IsFullTextIndexable;

	internal int TypeID;

	internal byte BlobType;

	internal string SqlType;

	internal StorageTypes StorageType;

	internal string DBStorageColumn;

	internal bool IsDefault;

	internal bool IsNumeric
	{
		get
		{
			if (!SqlType.Equals("INT", StringComparison.OrdinalIgnoreCase) && !SqlType.Equals("BIGINT", StringComparison.OrdinalIgnoreCase))
			{
				return SqlType.Equals("FLOAT", StringComparison.OrdinalIgnoreCase);
			}
			return true;
		}
	}

	internal PropertyDataType(IDataRecord rec)
	{
		TypeID = (int)rec["DataTypeID"];
		Name = (string)rec["Name"];
		DisplayName = (string)rec["FriendlyTypeName"];
		IsDefault = StringSupport.StringCompareInvariantCulture(Name, "string (Single Value)", ignoreCase: true) == 0;
		SqlType = (string)rec["DataTypeName"];
		object value = rec["MaxCharCount"];
		MaxCharCount = ((!Convert.IsDBNull(value)) ? Convert.ToInt32(value, NumberFormatInfo.InvariantInfo) : 0);
		IsFullTextIndexable = (bool)rec["IsFullTextIndexable"];
		AllowMultiValue = (bool)rec["AllowMultiValue"];
		AllowTaxonomic = (bool)rec["AllowTaxonomic"];
		BlobType = (byte)rec["BlobType"];
		IsEmail = (bool)rec["IsEmail"];
		IsURL = (bool)rec["IsURL"];
		IsPerson = (bool)rec["IsPerson"];
		IsHTML = (bool)rec["IsHTML"];
		switch (BlobType)
		{
		case byte.MaxValue:
			StorageType = StorageTypes.Picture;
			DBStorageColumn = "";
			break;
		case 3:
			StorageType = StorageTypes.BLOB;
			DBStorageColumn = "Image";
			break;
		case 2:
			StorageType = StorageTypes.Text;
			DBStorageColumn = "Text";
			break;
		default:
			StorageType = StorageTypes.Simple;
			DBStorageColumn = "PropertyVal";
			break;
		}
	}
}
