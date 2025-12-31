using System.Collections;
using System.Collections.Generic;

namespace Microsoft.BusinessData.Infrastructure.Collections;

/// <summary>Represents a special implementation of IReadOnlyDictionary, where the key is a string.</summary>
/// <typeparam name="TValue">The value parameter.</typeparam>
public interface IReadOnlyNamedDictionary<TValue> : IReadOnlyDictionary<string, TValue>, IReadOnlyCollection<KeyValuePair<string, TValue>>, IEnumerable<KeyValuePair<string, TValue>>, IEnumerable
{
}
