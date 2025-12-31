using System;

namespace Microsoft.Office.Server.ApplicationRegistry.SystemSpecific.Db;

/// <summary>Specifies all possible database access providers supported by the Business Data Catalog to use to connect to the back-end database, execute commands, and retrieve results.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
public enum DbAccessProvider
{
	/// <summary>Provides data access for Microsoft SQL Server version 7.0 or later.</summary>
	SqlServer,
	/// <summary>For data sources exposed using OLE DB.</summary>
	OleDb,
	/// <summary>For Oracle data sources. Supports Oracle client software version 8.1.7 and later.</summary>
	Oracle,
	/// <summary>For data sources exposed using ODBC.</summary>
	Odbc
}
