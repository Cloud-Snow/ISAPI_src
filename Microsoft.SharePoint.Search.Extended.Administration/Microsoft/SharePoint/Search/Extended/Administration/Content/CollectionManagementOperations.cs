using System.Collections.Generic;

namespace Microsoft.SharePoint.Search.Extended.Administration.Content;

internal interface CollectionManagementOperations
{
	ContentCollection AddCollection(ContentCollection template);

	ContentCollection GetCollectionByName(string collectionName);

	void ModifyCollection(ContentCollection template);

	void ClearCollection(ContentCollection template);

	IList<ContentCollection> GetAllCollections();

	IList<Pipeline> GetAllPipelines();

	bool DeleteCollection(ContentCollection collection);
}
