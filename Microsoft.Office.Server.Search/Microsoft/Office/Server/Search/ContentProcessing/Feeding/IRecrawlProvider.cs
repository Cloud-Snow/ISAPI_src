using System;

namespace Microsoft.Office.Server.Search.ContentProcessing.Feeding;

internal interface IRecrawlProvider
{
	int GetFeedsSince(DateTime date);

	Microsoft.Office.Server.Search.ContentProcessing.Feeding.RecrawlProgress GetRecrawlProgress(Guid tenantId, DateTime date);

	void RecrawlTenant(Guid tenantId);
}
