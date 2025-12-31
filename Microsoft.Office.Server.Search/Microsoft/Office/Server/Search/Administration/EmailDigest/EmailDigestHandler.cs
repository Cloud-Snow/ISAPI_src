using System;
using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Administration.EmailDigest;

internal class EmailDigestHandler
{
	private readonly SearchServiceApplication searchServiceApplication;

	internal EmailDigestHandler(SearchServiceApplication searchServiceApplication)
	{
		this.searchServiceApplication = searchServiceApplication;
		if (!Microsoft.Office.Server.Search.Administration.EmailDigest.EDRecipientsTableHelper.EmailDigestRecipientsTableExists(searchServiceApplication))
		{
			Microsoft.Office.Server.Search.Administration.EmailDigest.EDRecipientsTableHelper.CreateEmailDigestRecipientsTable(searchServiceApplication);
		}
		Microsoft.Office.Server.Search.Administration.EmailDigest.EDRecipientsTableHelper.CreateSprocRetrieveEmailDigestRecipients(searchServiceApplication);
		Microsoft.Office.Server.Search.Administration.EmailDigest.EDRecipientsTableHelper.CreateSprocUpdateEmailDigestSentTime(searchServiceApplication);
	}

	public List<string> GetEmailDigestRecipients(Guid? tenantId)
	{
		return Microsoft.Office.Server.Search.Administration.EmailDigest.EDRecipientsTableHelper.GetEmailDigestRecipients(searchServiceApplication, tenantId);
	}

	public void UpdateEmailDigestSentTime(List<string> updatedPeople, Guid? tenantId)
	{
		Microsoft.Office.Server.Search.Administration.EmailDigest.EDRecipientsTableHelper.UpdateEmailDigestSentTime(searchServiceApplication, updatedPeople, tenantId);
	}
}
