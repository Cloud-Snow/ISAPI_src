using System.Collections;
using System.Collections.Generic;

namespace Microsoft.BusinessData.Infrastructure.Collections;

/// <summary>Defines properties and methods that handle read-only collections.</summary>
/// <typeparam name="T">The type parameter of the items in the collection.</typeparam>
public interface IReadOnlyCollection<T> : IEnumerable<T>, IEnumerable
{
	/// <summary>Gets the number of items in the collection.</summary>
	/// <returns>An integer that represents the number of items in the collection.</returns>
	int Count { get; }

	/// <summary>Gets the item at a specified index.</summary>
	/// <param name="index">The index of the item to be returned.</param>
	T this[int index] { get; }

	/// <summary>Determines whether the collection contains a specific item.</summary>
	/// <returns>true if the item is found in the collection; otherwise, false.</returns>
	/// <param name="item">The item to search for.</param>
	bool Contains(T item);

	/// <summary>Copies the items of the collection to an array starting at a specified index.</summary>
	/// <param name="array">The array name.</param>
	/// <param name="arrayIndex">The index to start at.</param>
	void CopyTo(T[] array, int arrayIndex);
}
