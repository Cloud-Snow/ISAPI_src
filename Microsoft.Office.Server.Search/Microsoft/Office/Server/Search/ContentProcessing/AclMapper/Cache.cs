using Microsoft.Office.Server.Search.Administration.Utilities;

namespace Microsoft.Office.Server.Search.ContentProcessing.AclMapper;

internal class Cache<TK, TV> : Microsoft.Office.Server.Search.Administration.Utilities.TimedMemoryCache<TK, TV> where TK : class
{
	internal Cache(int cacheSize)
		: base(cacheSize, long.MaxValue)
	{
	}
}
