using System;

namespace Microsoft.BusinessData.Infrastructure;

/// <summary>Provides a wrapper for a byte array that represents a hash value of a larger structure or data element. </summary>
public sealed class HashCode : MarshalByRefObject
{
	private byte[] values;

	private int? hashValue;

	private string stringForm;

	/// <summary>Gets the size of the byte array representation of the wrapped hash code.</summary>
	/// <returns>The size of the byte array.</returns>
	public int Size => values.Length;

	/// <summary>Constructs the class so that the hash code object can be created with an array of bytes representing the hash value.</summary>
	/// <param name="hashCode">A byte array that represents the hash value.</param>
	public HashCode(byte[] hashCode)
	{
		if (hashCode == null || hashCode.Length == 0)
		{
			throw new ArgumentNullException("hashCode");
		}
		values = hashCode;
	}

	/// <summary>Constructs the class to create the hash code object with a base64-encoded string that contains the bytes representing the hash value.</summary>
	/// <param name="base64EncodedHashCode">A string that represents the hash value.</param>
	public HashCode(string base64EncodedHashCode)
	{
		if (string.IsNullOrEmpty(base64EncodedHashCode))
		{
			throw new ArgumentNullException("base64EncodedHashCode");
		}
		values = Convert.FromBase64String(base64EncodedHashCode);
	}

	/// <summary>Determines whether one hash value is equal to another.</summary>
	/// <returns>true if the two hash values are equal; otherwise, false.</returns>
	/// <param name="obj">The hash value to use for comparison.</param>
	public override bool Equals(object obj)
	{
		HashCode hashCode = obj as HashCode;
		if (hashCode != null)
		{
			if (hashCode.GetHashCode() != GetHashCode())
			{
				return false;
			}
			if (hashCode.Size == Size)
			{
				for (int i = 0; i < Size; i++)
				{
					if (values[i] != hashCode.values[i])
					{
						return false;
					}
				}
				return true;
			}
		}
		return false;
	}

	/// <summary>Returns a hash code value.</summary>
	/// <returns>An integer that represents the hash code.</returns>
	public override int GetHashCode()
	{
		if (!hashValue.HasValue)
		{
			int num = 0;
			for (int i = 0; i < values.Length; i++)
			{
				num ^= num << 8 * i % 4;
			}
			hashValue = num;
		}
		return hashValue.Value;
	}

	/// <summary>Converts the hash value to a string.</summary>
	/// <returns>The string that represents the hash value.</returns>
	public override string ToString()
	{
		if (stringForm == null)
		{
			stringForm = Convert.ToBase64String(values);
		}
		return stringForm;
	}

	/// <summary>Overloads the equality operator (==) so that it can be used to test the equality between two hash code values.</summary>
	/// <returns>true if the hash values are equal; otherwise, false.</returns>
	/// <param name="left">The hash value on the left.</param>
	/// <param name="right">The hash value on the right.</param>
	public static bool operator ==(HashCode left, HashCode right)
	{
		return object.Equals(left, right);
	}

	/// <summary>Overloads the inequality operator (!=) so that it can be used to test the inequality between two hash code values.</summary>
	/// <returns>true if the values are not equal to each other; otherwise, false.</returns>
	/// <param name="left">The hash value on the left.</param>
	/// <param name="right">The hash value on the right.</param>
	public static bool operator !=(HashCode left, HashCode right)
	{
		return !object.Equals(left, right);
	}
}
