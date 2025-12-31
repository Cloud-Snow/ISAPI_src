using System.Collections;
using System.Collections.Generic;

namespace Microsoft.BusinessData.Infrastructure.Collections;

/// <summary>Defines methods and properties that handle read-only dictionary collections.</summary>
/// <typeparam name="TKey">The key of the dictionary entry.</typeparam>
/// <typeparam name="TValue">The value at the dictionary entry.</typeparam>
public interface IReadOnlyDictionary<TKey, TValue> : IReadOnlyCollection<KeyValuePair<TKey, TValue>>, IEnumerable<KeyValuePair<TKey, TValue>>, IEnumerable
{
	/// <summary>Gets the collection of keys in the dictionary.</summary>
	/// <returns>The collection of keys in the dictionary.</returns>
	ICollection<TKey> Keys { get; }

	/// <summary>Gets the collection of values in the dictionary.</summary>
	/// <returns>The collection of values in the dictionary.</returns>
	ICollection<TValue> Values { get; }

	/// <summary>Gets the item that exists at a specified key.</summary>
	/// <param name="key">The specified key.</param>
	TValue this[TKey key] { get; }

	/// <summary>Determines whether the dictionary contains a specific key.</summary>
	/// <returns>true if the key is found; otherwise, false.</returns>
	/// <param name="key">The specified key to search for.</param>
	bool ContainsKey(TKey key);

	/// <summary>Determines whether a specified value is stored at a specified key in the dictionary.</summary>
	/// <returns>true if the value is found; otherwise, false.</returns>
	/// <param name="key">The specified key.</param>
	/// <param name="value">The value to search for at the specified key.</param>
	bool TryGetValue(TKey key, out TValue value);
}
