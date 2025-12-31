using System;
using System.Collections;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Search.Extended.Administration.Content;

internal class PipelineCollectionImpl : PipelineCollection, ICollection<Pipeline>, IEnumerable<Pipeline>, IEnumerable, ContentCollectionOperations
{
	private readonly CollectionManagementOperations PipelineOperations;

	private IList<Pipeline> pipelines;

	public Pipeline this[string name] => GetPipeline(name);

	public int Count => pipelines.Count;

	public bool IsReadOnly => true;

	internal PipelineCollectionImpl(CollectionManagementOperations pipelineOperations)
	{
		PipelineOperations = pipelineOperations;
		refresh();
	}

	private Pipeline GetPipeline(string name)
	{
		foreach (Pipeline pipeline in pipelines)
		{
			if (pipeline.Name.Equals(name))
			{
				return pipeline;
			}
		}
		return null;
	}

	public bool Contains(Pipeline pipeline)
	{
		return ContainsPipeline(pipeline.Name);
	}

	public bool ContainsPipeline(string name)
	{
		return GetPipeline(name) != null;
	}

	public void CopyTo(Pipeline[] array, int arrayIndex)
	{
		for (int i = 0; i < pipelines.Count && i + arrayIndex < array.Length; i++)
		{
			array[arrayIndex + i] = pipelines[i];
		}
	}

	public void Add(Pipeline pipeline)
	{
		throw new NotImplementedException();
	}

	public void Clear()
	{
		throw new NotImplementedException();
	}

	public bool Remove(Pipeline item)
	{
		throw new NotImplementedException();
	}

	public IEnumerator<Pipeline> GetEnumerator()
	{
		return pipelines.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	public void refresh()
	{
		pipelines = PipelineOperations.GetAllPipelines();
	}
}
