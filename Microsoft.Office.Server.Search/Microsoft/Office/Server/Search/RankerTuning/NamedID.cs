using System;

namespace Microsoft.Office.Server.Search.RankerTuning;

[Serializable]
public class NamedID<T> : INamedID<T>
{
	protected string _Name;

	protected T _ID;

	public virtual string Name
	{
		get
		{
			return _Name;
		}
		set
		{
			_Name = value;
		}
	}

	internal string NameForSql => _Name.Replace("'", "''");

	public T ID
	{
		get
		{
			return _ID;
		}
		set
		{
			_ID = value;
		}
	}

	public NamedID()
	{
	}

	internal NamedID(string name, T id)
	{
		_Name = name;
		_ID = id;
	}

	internal NamedID(NamedID<T> r)
	{
		_Name = r.Name;
		_ID = r.ID;
	}

	public override string ToString()
	{
		return $"{Name} ID:{ID}";
	}
}
