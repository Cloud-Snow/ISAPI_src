namespace Microsoft.Office.Server.Search.Monitoring;

internal struct NGenWrapper<T> where T : struct
{
	public T Value;

	public NGenWrapper(T value)
	{
		Value = value;
	}

	public static implicit operator T(Microsoft.Office.Server.Search.Monitoring.NGenWrapper<T> value)
	{
		return value.Value;
	}

	public static implicit operator Microsoft.Office.Server.Search.Monitoring.NGenWrapper<T>(T value)
	{
		return new Microsoft.Office.Server.Search.Monitoring.NGenWrapper<T>(value);
	}
}
