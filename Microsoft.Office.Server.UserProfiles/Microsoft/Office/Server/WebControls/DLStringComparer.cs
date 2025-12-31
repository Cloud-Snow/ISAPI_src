using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.WebControls;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code. Represents a distribution list string comparison operation that uses specific case and culture-based or ordinal comparison rules.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class DLStringComparer : StringComparer
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code. Specifies that the length used to generate the hash code for distribution list string comparison is 30 characters.</summary>
	protected const int CompareLength = 30;

	internal DLStringComparer()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code. Gets the hash code for the distribution list string.</summary>
	/// <returns>The <see cref="T:System.Int32" /> object that represents a 32-bit signed hash code calculated from the <paramref name="value" /> parameter.</returns>
	/// <param name="value">The <see cref="T:System.String" /> object that represents the distribution list string for which to get the hash code.</param>
	public override int GetHashCode(string value)
	{
		return GetHashCode(GetHashString(value));
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.Indicates whether the two distribution list strings are equal.</summary>
	/// <returns>true if <paramref name="x" /> and <paramref name="y" /> are equal; otherwise, false.</returns>
	/// <param name="x">A distribution list string to compare to <paramref name="y" />.</param>
	/// <param name="y">A distribution list string to compare to <paramref name="x" />.</param>
	public override bool Equals(string x, string y)
	{
		return Compare(GetHashString(x), GetHashString(y)) == 0;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.Compares two distribution list strings and returns an indication of their relative sort order.</summary>
	/// <returns>ValueMeaningLess than zerox is less than y.-or-x is null.Zerox is equal to y.Greater than zerox is greater than y.-or-y is null.</returns>
	/// <param name="x">A distribution list sting to compare to <paramref name="y" />.</param>
	/// <param name="y">A distribution list string to compare to <paramref name="x" />.</param>
	public override int Compare(string x, string y)
	{
		return GetHashCode(x).CompareTo(GetHashCode(y));
	}

	internal static string GetHashString(string value)
	{
		return value.Substring(0, checked(Math.Min(value.Length, 30) - 1));
	}
}
