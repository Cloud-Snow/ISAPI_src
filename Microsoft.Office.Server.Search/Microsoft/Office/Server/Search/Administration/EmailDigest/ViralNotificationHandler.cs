using System;
using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Administration.EmailDigest;

internal class ViralNotificationHandler
{
	private readonly SearchServiceApplication searchServiceApplication;

	internal ViralNotificationHandler(SearchServiceApplication searchServiceApplication)
	{
		this.searchServiceApplication = searchServiceApplication;
		if (!Microsoft.Office.Server.Search.Administration.EmailDigest.ViralNotificationTableHelper.ViralNotificationRecipientsTableExists(searchServiceApplication))
		{
			Microsoft.Office.Server.Search.Administration.EmailDigest.ViralNotificationTableHelper.CreateViralNotificationRecipientsTable(searchServiceApplication);
		}
		Microsoft.Office.Server.Search.Administration.EmailDigest.ViralNotificationTableHelper.CreateSprocRetrieveViralNotificationRecipients(searchServiceApplication);
		Microsoft.Office.Server.Search.Administration.EmailDigest.ViralNotificationTableHelper.CreateSprocUpdateViralNotificationSentTime(searchServiceApplication);
	}

	internal void UpdateViralNotificationSentTime(List<string> updatedPeople, Guid? tenantId)
	{
		Microsoft.Office.Server.Search.Administration.EmailDigest.ViralNotificationTableHelper.UpdateViralNotificationSentTime(searchServiceApplication, updatedPeople, tenantId);
	}

	internal List<ViralNotificationRecipient> GetViralNotificationRecipients(Guid? tenantId)
	{
		return Microsoft.Office.Server.Search.Administration.EmailDigest.ViralNotificationTableHelper.GetViralNotificationRecipients(searchServiceApplication, tenantId);
	}
}
