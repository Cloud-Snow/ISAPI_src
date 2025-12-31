using System;
using Microsoft.SharePoint.Administration;

namespace Microsoft.SharePoint.Taxonomy.Internal;

internal sealed class TaxonomyDatabaseExtensionConnectionInfo : ITaxonomyDatabaseConnectionInfo
{
	private SPContentDatabase database;

	public string ConnectionString => database.DatabaseConnectionString;

	public TaxonomyDatabaseKind DatabaseKind => TaxonomyDatabaseKind.ContentDatabase;

	public Guid ContentDatabaseId => database.Id;

	public Version DatabaseSprocsVersion => new Version(16, 0, 6, 0);

	public TaxonomyDatabaseExtensionConnectionInfo(SPContentDatabase database)
	{
		this.database = database;
		if (database.Id == Guid.Empty)
		{
			throw new ArgumentException(Resources.GetString("InvalidParameterObject"));
		}
	}
}
