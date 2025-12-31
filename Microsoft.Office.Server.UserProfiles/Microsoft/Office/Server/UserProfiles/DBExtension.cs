using System.Data.SqlClient;
using System.Globalization;

namespace Microsoft.Office.Server.UserProfiles;

internal static class DBExtension
{
	public static void SetCommandText(this SqlCommand command, string schema, string commandText)
	{
		command.CommandText = string.Format(CultureInfo.InvariantCulture, "[{0}].[{1}]", new object[2] { schema, commandText });
	}

	public static void SetCommandTextWithSchema(this SqlCommand command, string schema, string commandText)
	{
		command.CommandText = string.Format(CultureInfo.InvariantCulture, commandText, new object[1] { schema });
	}
}
