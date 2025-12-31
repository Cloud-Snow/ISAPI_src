using System;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.UserProfiles;

internal class PropMigrationData
{
	[Flags]
	internal enum EPropertyFlags
	{
		Empty = 0,
		RichText = 1,
		DateOnly = 2,
		Url = 4
	}

	internal EPropertyFlags Flags;

	internal LocalizedStringManager WSSDisplayName;

	internal string WSSDisplayNameDefaultLanguage;

	internal SPFieldType WSSFieldType;

	internal Property Prop;

	private static SPFieldType TypeConvert(PropertyDataType pdt, Property prop, out EPropertyFlags flags)
	{
		flags = EPropertyFlags.Empty;
		string text;
		if ((text = pdt.Name.ToLowerInvariant()) != null && text == "url")
		{
			flags |= EPropertyFlags.Url;
		}
		if (prop.IsMultivalued)
		{
			return SPFieldType.Note;
		}
		if ((flags & EPropertyFlags.Url) != EPropertyFlags.Empty)
		{
			return SPFieldType.URL;
		}
		switch (pdt.SqlType.ToLowerInvariant())
		{
		case "int":
			return SPFieldType.Integer;
		case "float":
		case "bigint":
			return SPFieldType.Number;
		case "datetime":
			if (prop.Type == "datenoyear" || prop.Type == "date")
			{
				flags |= EPropertyFlags.DateOnly;
			}
			return SPFieldType.DateTime;
		case "nvarchar":
		{
			string type = prop.Type;
			if (prop.Length > 255 || type.Equals("html", StringComparison.OrdinalIgnoreCase))
			{
				if (type.Equals("html", StringComparison.OrdinalIgnoreCase))
				{
					flags |= EPropertyFlags.RichText;
				}
				return SPFieldType.Note;
			}
			return SPFieldType.Text;
		}
		case "bit":
			return SPFieldType.Boolean;
		case "uniqueidentifier":
			return SPFieldType.Text;
		default:
			return SPFieldType.Invalid;
		}
	}

	internal PropMigrationData(Property prop, SPFieldType ftWSS, EPropertyFlags flags)
	{
		WSSDisplayName = prop.DisplayNameLocalized;
		WSSDisplayNameDefaultLanguage = prop.DisplayName;
		Prop = prop;
		WSSFieldType = ftWSS;
		Flags = flags;
	}

	internal static Microsoft.Office.Server.UserProfiles.PropMigrationData CreateSinglePropMigrationData(PropertyDataTypeCollection pdtcol, Property prop)
	{
		if (!prop.IsReplicable)
		{
			return null;
		}
		EPropertyFlags flags;
		SPFieldType sPFieldType = TypeConvert(pdtcol[prop.Type], prop, out flags);
		if (sPFieldType != SPFieldType.Invalid)
		{
			return new Microsoft.Office.Server.UserProfiles.PropMigrationData(prop, sPFieldType, flags);
		}
		return null;
	}
}
