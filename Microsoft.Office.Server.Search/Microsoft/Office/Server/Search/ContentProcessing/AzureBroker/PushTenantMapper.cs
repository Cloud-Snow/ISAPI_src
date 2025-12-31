using System;
using Microsoft.Ceres.ContentEngine.ContentPush.AzureBroker;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.ContentProcessing.AzureBroker;

internal class PushTenantMapper : IPushTenantMapper
{
	private const string DefaultIndexPartitionIdPropertyKey = "SearchContentService_DefaultIndexPartitionId";

	private readonly SearchServiceApplication searchServiceApplication;

	private readonly Guid defaultIndexPartitionId;

	private readonly bool failOnMissingMapping;

	private readonly bool identityMapping = true;

	private static object GetDefaultIndexPartitionId(SearchServiceApplication ssa)
	{
		if (ssa == null)
		{
			return null;
		}
		try
		{
			return ssa.GetProperty("SearchContentService_DefaultIndexPartitionId");
		}
		catch (Exception)
		{
			return null;
		}
	}

	internal PushTenantMapper(SearchServiceApplication searchServiceApplication)
		: this(searchServiceApplication, GetDefaultIndexPartitionId(searchServiceApplication))
	{
	}

	internal PushTenantMapper(SearchServiceApplication searchServiceApplication, object defaultIndexPartitionId)
	{
		this.searchServiceApplication = searchServiceApplication;
		if (defaultIndexPartitionId == null)
		{
			failOnMissingMapping = false;
			identityMapping = true;
			return;
		}
		if (defaultIndexPartitionId is Guid)
		{
			this.defaultIndexPartitionId = (Guid)defaultIndexPartitionId;
			return;
		}
		if (!(defaultIndexPartitionId is string text))
		{
			failOnMissingMapping = true;
			identityMapping = false;
			throw new ArgumentException(string.Format("Cannot initialize push tenant mapper, SSA property {0} has invalid value", "SearchContentService_DefaultIndexPartitionId"));
		}
		if (string.IsNullOrWhiteSpace(text))
		{
			failOnMissingMapping = false;
			identityMapping = true;
			return;
		}
		if ("default".Equals(text, StringComparison.OrdinalIgnoreCase))
		{
			failOnMissingMapping = false;
			identityMapping = false;
			this.defaultIndexPartitionId = SearchObjectOwner.DefaultTenantId;
			return;
		}
		if ("fail".Equals(text, StringComparison.OrdinalIgnoreCase))
		{
			failOnMissingMapping = true;
			identityMapping = false;
			return;
		}
		try
		{
			this.defaultIndexPartitionId = Guid.Parse(text);
			failOnMissingMapping = false;
			identityMapping = false;
		}
		catch (FormatException)
		{
			failOnMissingMapping = true;
			identityMapping = false;
			throw new ArgumentException(string.Format("Cannot initialize push tenant mapper, SSA property {0} is not a valid GUID", "SearchContentService_DefaultIndexPartitionId"));
		}
	}

	public Guid GetIndexPartitionId(Guid pushTenantId)
	{
		if (searchServiceApplication == null)
		{
			return pushTenantId;
		}
		PushTenantInformation pushTenantInfo = searchServiceApplication.GetPushTenantInfo(pushTenantId);
		if (pushTenantInfo == null)
		{
			if (failOnMissingMapping)
			{
				throw new InvalidOperationException($"Invalid push tenant ID: {pushTenantId}, no mapping and no default exists");
			}
			if (identityMapping)
			{
				return pushTenantId;
			}
			return defaultIndexPartitionId;
		}
		return pushTenantInfo.IndexPartitionId;
	}
}
