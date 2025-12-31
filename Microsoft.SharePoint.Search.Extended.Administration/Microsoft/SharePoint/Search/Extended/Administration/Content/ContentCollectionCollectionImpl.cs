using System;
using System.Collections;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Search.Extended.Administration.Content;

internal class ContentCollectionCollectionImpl : ContentCollectionCollection, ICollection<ContentCollection>, IEnumerable<ContentCollection>, IEnumerable, ContentCollectionOperations
{
	private readonly CollectionManagementOperations collectionManagement;

	private IList<ContentCollection> collections;

	public ContentCollection this[string name] => GetCollection(name);

	public int Count => collections.Count;

	public bool IsReadOnly
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	public ContentCollectionCollectionImpl(CollectionManagementOperations collectionOperations)
	{
		collectionManagement = collectionOperations;
		refresh();
	}

	public ContentCollection AddCollection(string name, string description, string pipeline)
	{
		return AddCollection(name, description, new PipelineImpl(pipeline));
	}

	public ContentCollection AddCollection(string name, string description)
	{
		return AddCollection(name, description, new PipelineImpl());
	}

	public ContentCollection AddCollection(string name, string description, Pipeline pipeline)
	{
		if (name == null)
		{
			throw new ArgumentNullException("The collection name cannot be null");
		}
		collectionManagement.AddCollection(new ContentCollectionImpl(name, description, pipeline));
		refresh();
		return this[name];
	}

	public void refresh()
	{
		collections = collectionManagement.GetAllCollections();
	}

	private bool DeleteCollection(ContentCollection collection)
	{
		if (collection == null)
		{
			throw new ArgumentNullException("The collection cannot be null");
		}
		return collectionManagement.DeleteCollection(collection);
	}

	public void ClearCollection(ContentCollection collection, bool resumeFeeding)
	{
		if (collection == null)
		{
			throw new ArgumentNullException("The collection cannot be null");
		}
		collectionManagement.ClearCollection(collection);
	}

	public void ModifyCollection(ContentCollection collection)
	{
		if (collection == null)
		{
			throw new ArgumentNullException("The collection cannot be null");
		}
		collectionManagement.ModifyCollection(collection);
		refresh();
	}

	public void ClearCollection(ContentCollection collection)
	{
		if (collection == null)
		{
			throw new ArgumentNullException("The collection cannot be null");
		}
		collectionManagement.ClearCollection(collection);
	}

	public IEnumerator<ContentCollection> GetEnumerator()
	{
		return collections.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	public void Add(ContentCollection item)
	{
		AddCollection(item.Name, item.Description, item.Pipeline);
	}

	public void Clear()
	{
		throw new NotImplementedException();
	}

	public bool Contains(ContentCollection item)
	{
		return ContainsCollection(item.Name);
	}

	private ContentCollection GetCollection(string name)
	{
		if (name == null)
		{
			throw new ArgumentNullException("The collection name cannot be null");
		}
		using (IEnumerator<ContentCollection> enumerator = GetEnumerator())
		{
			while (enumerator.MoveNext())
			{
				ContentCollection current = enumerator.Current;
				if (current.Name.Equals(name))
				{
					return current;
				}
			}
		}
		return null;
	}

	public bool ContainsCollection(string name)
	{
		return GetCollection(name) != null;
	}

	public void CopyTo(ContentCollection[] array, int arrayIndex)
	{
		for (int i = 0; i < collections.Count && i + arrayIndex < array.Length; i++)
		{
			array[arrayIndex + i] = collections[i];
		}
	}

	public bool Remove(ContentCollection item)
	{
		return DeleteCollection(new ContentCollectionImpl(item.Name, "", new PipelineImpl()));
	}
}
