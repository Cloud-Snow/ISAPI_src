namespace Microsoft.Office.Server.Search;

internal struct NGenWrapper<T> where T : struct
{
	public T Value;

	public NGenWrapper(T value)
	{
		Value = value;
	}

	public static implicit operator T(Microsoft.Office.Server.Search.NGenWrapper<T> value)
	{
		return value.Value;
	}

	public static implicit operator Microsoft.Office.Server.Search.NGenWrapper<T>(T value)
	{
		return new Microsoft.Office.Server.Search.NGenWrapper<T>(value);
	}
}
