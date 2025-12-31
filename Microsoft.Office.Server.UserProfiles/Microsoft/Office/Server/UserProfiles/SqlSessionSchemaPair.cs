using Microsoft.Office.Server.Data;

namespace Microsoft.Office.Server.UserProfiles;

internal class SqlSessionSchemaPair
{
	public SqlSession Session { get; set; }

	public string SchemaName { get; set; }
}
