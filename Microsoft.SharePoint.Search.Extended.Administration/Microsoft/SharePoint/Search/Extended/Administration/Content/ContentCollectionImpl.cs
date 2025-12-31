using System;

namespace Microsoft.SharePoint.Search.Extended.Administration.Content;

internal class ContentCollectionImpl : ContentCollection, Updatable
{
	private string _description;

	private Pipeline _pipeline;

	private readonly CollectionManagementOperations Operations;

	public string Name { get; private set; }

	public string Created { get; private set; }

	public string Cleared { get; private set; }

	public DateTime? LastInput { get; private set; }

	public int DocumentCount { get; private set; }

	public string Description
	{
		get
		{
			return _description;
		}
		set
		{
			_description = value;
			UpdateProperty();
		}
	}

	public Pipeline Pipeline
	{
		get
		{
			return _pipeline;
		}
		set
		{
			_pipeline = value;
			UpdateProperty();
		}
	}

	public ContentCollectionImpl(string name, string description)
		: this(name, description, new PipelineImpl())
	{
	}

	public ContentCollectionImpl(string name, string description, Pipeline pipeline)
		: this(name, description, pipeline, null, 0)
	{
	}

	public ContentCollectionImpl(string name, string description, Pipeline pipeline, DateTime? lastInput, int numDocs)
		: this(null, name, description, pipeline, lastInput, numDocs)
	{
	}

	public ContentCollectionImpl(CollectionManagementOperations operations, string name, string description, Pipeline pipeline, DateTime? lastInput, int numDocs)
		: this(null, name, description, pipeline, "", "", lastInput, numDocs)
	{
	}

	public ContentCollectionImpl(CollectionManagementOperations operations, string name, string description, Pipeline pipeline, string created, string cleared, DateTime? lastInput, int numDocs)
	{
		Operations = operations;
		Name = name;
		_description = description;
		_pipeline = pipeline;
		DocumentCount = numDocs;
		if (numDocs > 0 && lastInput.HasValue)
		{
			LastInput = lastInput.Value.ToLocalTime();
		}
		Created = created;
		Cleared = cleared;
	}

	public override int GetHashCode()
	{
		return Name.GetHashCode();
	}

	public void UpdateProperty()
	{
		Operations.ModifyCollection(this);
	}

	public override bool Equals(object obj)
	{
		if (MaybeEquals(obj))
		{
			return Eq(Name, ((ContentCollectionImpl)obj).Name);
		}
		return false;
	}

	protected bool MaybeEquals(object o)
	{
		if (o == this)
		{
			return true;
		}
		return o?.GetType().Equals(GetType()) ?? false;
	}

	protected static bool Eq(object o1, object o2)
	{
		if (o1 == null || !o1.Equals(o2))
		{
			if (o1 == null)
			{
				return o2 == null;
			}
			return false;
		}
		return true;
	}
}
