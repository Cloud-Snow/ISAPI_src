using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.EmailDigest;

internal interface IDocumentDataSource
{
	List<Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument> GetEmailDigestDocuments();

	void GetActorDataFromIndex(List<string> actorIds, List<Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument> documents);
}
