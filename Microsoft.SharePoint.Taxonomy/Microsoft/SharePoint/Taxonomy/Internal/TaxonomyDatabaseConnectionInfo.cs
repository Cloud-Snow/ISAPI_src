using System;

namespace Microsoft.SharePoint.Taxonomy.Internal;

internal sealed class TaxonomyDatabaseConnectionInfo : ITaxonomyDatabaseConnectionInfo
{
	private MetadataWebServiceDatabase database;

	public string ConnectionString => database.DatabaseConnectionString;

	public TaxonomyDatabaseKind DatabaseKind => TaxonomyDatabaseKind.ServiceDatabase;

	public Guid ContentDatabaseId => Guid.Empty;

	public Version DatabaseSprocsVersion => database.DatabaseSprocsVersion;

	public TaxonomyDatabaseConnectionInfo(MetadataWebServiceDatabase database)
	{
		this.database = database;
	}
}
