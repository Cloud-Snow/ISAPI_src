namespace Microsoft.SharePoint.Search.Extended.Administration.Content;

internal class PipelineImpl : Pipeline
{
	public string Name { get; set; }

	public PipelineImpl()
	{
		Name = CollectionConstants.Office14;
	}

	public PipelineImpl(string name)
	{
		Name = name;
	}

	public override string ToString()
	{
		return Name;
	}

	public override int GetHashCode()
	{
		return Name.GetHashCode();
	}

	public override bool Equals(object obj)
	{
		if (MaybeEquals(obj))
		{
			return Eq(((PipelineImpl)obj).Name, Name);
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
