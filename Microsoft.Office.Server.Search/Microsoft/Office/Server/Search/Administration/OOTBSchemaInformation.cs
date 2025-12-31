using Microsoft.Office.Server.Data;

namespace Microsoft.Office.Server.Search.Administration;

public class OOTBSchemaInformation
{
	public static void Dump()
	{
		Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS((SqlSession)null);
		oOTBSchemaDefinitionOSS.Dump();
	}
}
