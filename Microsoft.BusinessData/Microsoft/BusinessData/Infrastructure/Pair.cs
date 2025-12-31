using System;
using System.Globalization;
using System.Text;

namespace Microsoft.BusinessData.Infrastructure;

/// <summary>Represents a container for a pair of reference type instances.</summary>
/// <typeparam name="T1">A reference type.</typeparam>
/// <typeparam name="T2">A reference type.</typeparam>
[Serializable]
public struct Pair<T1, T2> where T1 : class where T2 : class
{
	private T1 t1;

	private T2 t2;

	/// <summary>Gets the first value in the pair.</summary>
	public T1 First => t1;

	public T2 Second => t2;

	/// <summary>Determines whether either first or second values are null.</summary>
	/// <returns>true if either first or second values are null; otherwise, false.</returns>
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

	/// <summary>Determines whether either value of the pair is null.</summary>
	/// <returns>true either value of the pair is null; otherwise, false.</returns>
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

	/// <summary>Constructs a pair of values from the given values.</summary>
	/// <param name="t1">The first value.</param>
	/// <param name="t2">The second value.</param>
	public Pair(T1 t1, T2 t2)
	{
		this.t1 = t1;
		this.t2 = t2;
	}

	/// <summary>Provides a string representation of the two values in the pair. </summary>
	/// <returns>The string representation of the pair.</returns>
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

	/// <summary>Indicates whether the values and the types of values in this pair and the supplied pair are the same.</summary>
	/// <returns>true if the values and the types of values in this pair and the supplied pair are the same; otherwise, false.</returns>
	/// <param name="obj">The pair to compare to.</param>
	public override bool Equals(object obj)
	{
		bool flag = false;
		if (obj != null && GetType().Equals(obj.GetType()))
		{
			Pair<T1, T2> pair = (Pair<T1, T2>)obj;
			flag = true;
			if (t1 != null)
			{
				int num;
				if (flag)
				{
					ref T1 reference = ref t1;
					T1 obj2 = pair.t1;
					num = (reference.Equals(obj2) ? 1 : 0);
				}
				else
				{
					num = 0;
				}
				flag = (byte)num != 0;
			}
			if (t2 != null)
			{
				int num2;
				if (flag)
				{
					ref T2 reference2 = ref t2;
					T2 obj3 = pair.t2;
					num2 = (reference2.Equals(obj3) ? 1 : 0);
				}
				else
				{
					num2 = 0;
				}
				flag = (byte)num2 != 0;
			}
		}
		return flag;
	}

	/// <summary>Gets the hash code of the two reference type instances.</summary>
	/// <returns>The hash code.</returns>
	public override int GetHashCode()
	{
		return ((ValueType)this).GetHashCode();
	}

	/// <summary>Determines whether the values and the types of values in this pair and those in a supplied pair are the same.</summary>
	/// <returns>true if the values and the types of values in this pair and the supplied pair are the same; otherwise, false.</returns>
	/// <param name="p1">The first pair to compare.</param>
	/// <param name="p2">The second pair to compare.</param>
	public static bool operator ==(Pair<T1, T2> p1, Pair<T1, T2> p2)
	{
		return p1.Equals(p2);
	}

	/// <summary>Determines whether the values and the types of values in this pair and those in a supplied pair are not the same.</summary>
	/// <returns>true if the values and the types of values in this pair and the supplied pair are not the same; otherwise, false.</returns>
	/// <param name="p1">The first pair to compare.</param>
	/// <param name="p2">The second pair to compare.</param>
	public static bool operator !=(Pair<T1, T2> p1, Pair<T1, T2> p2)
	{
		return !p1.Equals(p2);
	}

	/// <summary>Replaces the {0} and {1} tokens in the supplied format string with the string values of the first and second values in the pair.</summary>
	/// <returns>The string representation of the pair.</returns>
	/// <param name="format">The supplied format.</param>
	public string ToString(string format)
	{
		if (format == null)
		{
			throw new ArgumentNullException("format");
		}
		return string.Format(CultureInfo.CurrentCulture, format, new object[2] { First, Second });
	}
}
