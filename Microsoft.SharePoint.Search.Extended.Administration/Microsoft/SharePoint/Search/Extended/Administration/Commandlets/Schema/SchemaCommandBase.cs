using System;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

internal abstract class SchemaCommandBase : CommandBase, IDisposable
{
	public const string SCHEMA_PREFIX = "FASTSearchMetadata";

	public const string NEW_PREFIX = "New-FASTSearchMetadata";

	public const string GET_PREFIX = "Get-FASTSearchMetadata";

	public const string SET_PREFIX = "Set-FASTSearchMetadata";

	public const string REMOVE_PREFIX = "Remove-FASTSearchMetadata";

	public const string CRAWLED_PROPERTY = "CrawledProperty";

	public const string MANAGED_PROPERTY = "ManagedProperty";

	public const string FULL_TEXT_INDEX = "FullTextIndex";

	public const string RANK_PROFILE = "RankProfile";

	public const string CATEGORY = "Category";

	public const string FULL_TEXT_INDEX_MAPPING = "FullTextIndexMapping";

	public const string CRAWLED_PROPERTY_MAPPING = "CrawledPropertyMapping";

	public const string NEW_MANAGED_PROPERTY_COMMAND = "New-FASTSearchMetadataManagedProperty";

	public const string NEW_CATEGORY_COMMAND = "New-FASTSearchMetadataCategory";

	public const string NEW_FULLTEXT_INDEX_COMMAND = "New-FASTSearchMetadataFullTextIndex";

	public const string NEW_RANK_PROFILE_COMMAND = "New-FASTSearchMetadataRankProfile";

	public const string NEW_CRAWLED_PROPERTY_COMMAND = "New-FASTSearchMetadataCrawledProperty";

	public const string NEW_FULLTEXT_INDEX_MAPPING_COMMAND = "New-FASTSearchMetadataFullTextIndexMapping";

	public const string NEW_CRAWLED_PROPERTY_MAPPING_COMMAND = "New-FASTSearchMetadataCrawledPropertyMapping";

	public const string GET_MANAGED_PROPERTY_COMMAND = "Get-FASTSearchMetadataManagedProperty";

	public const string GET_CATEGORY_COMMAND = "Get-FASTSearchMetadataCategory";

	public const string GET_FULL_TEXT_INDEX_COMMAND = "Get-FASTSearchMetadataFullTextIndex";

	public const string GET_RANK_PROFILE_COMMAND = "Get-FASTSearchMetadataRankProfile";

	public const string GET_CRAWLED_PROPERTY_COMMAND = "Get-FASTSearchMetadataCrawledProperty";

	public const string GET_FULLTEXT_INDEX_MAPPING_COMMAND = "Get-FASTSearchMetadataFullTextIndexMapping";

	public const string GET_CRAWLED_PROPERTY_MAPPING_COMMAND = "Get-FASTSearchMetadataCrawledPropertyMapping";

	public const string SET_MANAGED_PROPERTY_COMMAND = "Set-FASTSearchMetadataManagedProperty";

	public const string SET_CATEGORY_COMMAND = "Set-FASTSearchMetadataCategory";

	public const string SET_FULL_TEXT_INDEX_COMMAND = "Set-FASTSearchMetadataFullTextIndex";

	public const string SET_RANK_PROFILE_COMMAND = "Set-FASTSearchMetadataRankProfile";

	public const string SET_CRAWLED_PROPERTY_COMMAND = "Set-FASTSearchMetadataCrawledProperty";

	public const string SET_FULLTEXT_INDEX_MAPPING_COMMAND = "Set-FASTSearchMetadataFullTextIndexMapping";

	public const string SET_CRAWLED_PROPERTY_MAPPING_COMMAND = "Set-FASTSearchMetadataCrawledPropertyMapping";

	public const string REMOVE_MANAGED_PROPERTY_COMMAND = "Remove-FASTSearchMetadataManagedProperty";

	public const string REMOVE_CATEGORY_COMMAND = "Remove-FASTSearchMetadataCategory";

	public const string REMOVE_FULLTEXT_INDEX_COMMAND = "Remove-FASTSearchMetadataFullTextIndex";

	public const string REMOVE_RANK_PROFILE_COMMAND = "Remove-FASTSearchMetadataRankProfile";

	public const string REMOVE_FULLTEXT_INDEX_MAPPING_COMMAND = "Remove-FASTSearchMetadataFullTextIndexMapping";

	public const string REMOVE_CRAWLED_PROPERTY_MAPPING_COMMAND = "Remove-FASTSearchMetadataCrawledPropertyMapping";

	private static SchemaContext privateContext;

	protected Microsoft.SharePoint.Search.Extended.Administration.Schema.Schema Schema
	{
		get
		{
			if (privateContext == null)
			{
				WriteDebug("Creating new schema context");
				privateContext = new SchemaContext();
			}
			return privateContext.Schema;
		}
	}

	protected override void BeginProcessingInternal()
	{
		WriteDebug("BeginProcessing on schema command base");
	}

	protected override void ProcessRecordInternal()
	{
		WriteDebug("Process on schema command base");
	}

	protected override void EndProcessingInternal()
	{
		WriteDebug("EndProcessing on schema command base");
	}

	protected override void StopProcessingInternal()
	{
	}

	public new void Dispose()
	{
		base.Dispose();
		GC.SuppressFinalize(this);
	}

	~SchemaCommandBase()
	{
		PerformCleanup();
	}

	private void PerformCleanup()
	{
		if (privateContext != null)
		{
			privateContext.Dispose();
			privateContext = null;
		}
	}
}
