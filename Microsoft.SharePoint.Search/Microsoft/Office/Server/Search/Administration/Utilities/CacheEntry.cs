namespace Microsoft.Office.Server.Search.Administration.Utilities;

internal class CacheEntry<KeyT, ValueT> where KeyT : class
{
	internal KeyT Key;

	internal ValueT Value;

	internal long Created;

	internal bool Used;
}
