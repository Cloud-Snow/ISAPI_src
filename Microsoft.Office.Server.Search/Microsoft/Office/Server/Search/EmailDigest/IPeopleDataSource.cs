using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.EmailDigest;

internal interface IPeopleDataSource
{
	List<Microsoft.Office.Server.Search.EmailDigest.EmailDigestPerson> GetEmailDigestRecipients();

	void UpdateEmailDigestSentTime(List<Microsoft.Office.Server.Search.EmailDigest.EmailDigestPerson> people);

	string GetCurrentUserHostUrl(string currentUserEmailAddress);
}
