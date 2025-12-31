using System;
using System.Globalization;
using System.Text;

namespace Microsoft.Office.Server.ApplicationRegistry.Infrastructure;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
/// <typeparam name="T1"></typeparam>
/// <typeparam name="T2"></typeparam>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
public struct Pair<T1, T2> where T1 : class where T2 : class
{
	private T1 t1;

	private T2 t2;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public T1 First => t1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public T2 Second => t2;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public bool IsEmpty
	{
		get
		{
			if (t1 != null)
			{
				return t2 == null;
			}
			return true;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public bool IsNullOrEmpty
	{
		get
		{
			if (First != null)
			{
				return Second == null;
			}
			return true;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="t1"></param>
	/// <param name="t2"></param>
	public Pair(T1 t1, T2 t2)
	{
		this.t1 = t1;
		this.t2 = t2;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override string ToString()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append('[');
		if (First != null)
		{
			T1 first = First;
			stringBuilder.Append(first.ToString());
		}
		stringBuilder.Append(", ");
		if (Second != null)
		{
			T2 second = Second;
			stringBuilder.Append(second.ToString());
		}
		stringBuilder.Append(']');
		return stringBuilder.ToString();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="obj"></param>
	public override bool Equals(object obj)
	{
		throw new NotImplementedException("");
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override int GetHashCode()
	{
		return ((ValueType)this).GetHashCode();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="p1"></param>
	/// <param name="p2"></param>
	public static bool operator ==(Pair<T1, T2> p1, Pair<T1, T2> p2)
	{
		return p1.Equals(p2);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="p1"></param>
	/// <param name="p2"></param>
	public static bool operator !=(Pair<T1, T2> p1, Pair<T1, T2> p2)
	{
		return !p1.Equals(p2);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="format"></param>
	public string ToString(string format)
	{
		if (format == null)
		{
			throw new ArgumentNullException("format");
		}
		return string.Format(CultureInfo.CurrentCulture, format, new object[2] { First, Second });
	}
}
