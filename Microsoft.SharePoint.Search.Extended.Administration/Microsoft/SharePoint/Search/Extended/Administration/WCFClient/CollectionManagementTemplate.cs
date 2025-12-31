using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Content;
using Microsoft.SharePoint.Search.Extended.Administration.Service;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

internal class CollectionManagementTemplate : ServiceClient<ServiceLocator<ContentCollectionService>, ContentCollectionService>, CollectionManagementOperations
{
	public CollectionManagementTemplate(ServiceLocator<ContentCollectionService> serviceLocator)
		: base(serviceLocator)
	{
	}

	public ContentCollection AddCollection(ContentCollection template)
	{
		ContentCollectionDTO contentCollectionDTO = interceptor.Execute(() => base.Service.AddCollection(getContentCollectionDTO(template)));
		return new ContentCollectionImpl(this, contentCollectionDTO.Name, contentCollectionDTO.Description, new PipelineImpl(contentCollectionDTO.Pipeline), contentCollectionDTO.Created, contentCollectionDTO.Cleared, contentCollectionDTO.LastInput, contentCollectionDTO.NumDocs);
	}

	private static ContentCollectionDTO getContentCollectionDTO(ContentCollection template)
	{
		string pipeline = ((template.Pipeline == null) ? null : template.Pipeline.Name);
		return new ContentCollectionDTO(template.Name, template.Description, pipeline, template.Created, template.Cleared);
	}

	public ContentCollection GetCollectionByName(string collectionName)
	{
		ContentCollectionDTO contentCollectionDTO = interceptor.Execute(() => base.Service.GetCollection(collectionName));
		string name = contentCollectionDTO.Pipeline ?? "";
		return new ContentCollectionImpl(this, contentCollectionDTO.Name, contentCollectionDTO.Description, new PipelineImpl(name), contentCollectionDTO.Created, contentCollectionDTO.Cleared, contentCollectionDTO.LastInput, contentCollectionDTO.NumDocs);
	}

	public void ModifyCollection(ContentCollection template)
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.ModifyCollection(getContentCollectionDTO(template));
		});
	}

	public IList<ContentCollection> GetAllCollections()
	{
		IList<ContentCollectionDTO> list = interceptor.Execute(() => base.Service.GetAllCollections());
		List<ContentCollection> list2 = new List<ContentCollection>();
		foreach (ContentCollectionDTO item in list)
		{
			list2.Add(new ContentCollectionImpl(this, item.Name, item.Description, new PipelineImpl(item.Pipeline), item.Created, item.Cleared, item.LastInput, item.NumDocs));
		}
		return list2;
	}

	public IList<Pipeline> GetAllPipelines()
	{
		IList<string> list = interceptor.Execute(() => base.Service.GetAllPipelines());
		List<Pipeline> list2 = new List<Pipeline>();
		foreach (string item in list)
		{
			list2.Add(new PipelineImpl(item));
		}
		return list2;
	}

	public bool DeleteCollection(ContentCollection collection)
	{
		return interceptor.Execute(() => base.Service.DeleteCollection(collection.Name));
	}

	public void ClearCollection(ContentCollection collection)
	{
		ClearCollection(collection, resumeFeeding: true);
	}

	public void ClearCollection(ContentCollection collection, bool resumeFeeding)
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.ClearCollection(collection.Name, resumeFeeding);
		});
	}
}
