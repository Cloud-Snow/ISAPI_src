using System.Collections.Generic;
using System.IO;
using System.Linq;
using Microsoft.Office.Server.Search.EmailDigest.Common;

namespace Microsoft.Office.Server.Search.EmailDigest;

internal class EmailDigestTenantCache : TenantCacheBase
{
	internal Dictionary<string, Microsoft.Office.Server.Search.EmailDigest.Person> PersonsCache { get; set; }

	internal Dictionary<string, Microsoft.Office.Server.Search.EmailDigest.UserPicture> UserPicturesCache { get; set; }

	internal Stream CachedDefaultUserProfilePictureStream { get; set; }

	public EmailDigestTenantCache()
	{
		PersonsCache = new Dictionary<string, Microsoft.Office.Server.Search.EmailDigest.Person>();
		UserPicturesCache = new Dictionary<string, Microsoft.Office.Server.Search.EmailDigest.UserPicture>();
	}

	public new void Dispose()
	{
		base.Dispose();
		if (UserPicturesCache != null)
		{
			foreach (KeyValuePair<string, Microsoft.Office.Server.Search.EmailDigest.UserPicture> item in UserPicturesCache.Where((KeyValuePair<string, Microsoft.Office.Server.Search.EmailDigest.UserPicture> picture) => picture.Value.Data != null))
			{
				item.Value.Data.Dispose();
			}
		}
		if (CachedDefaultUserProfilePictureStream != null)
		{
			CachedDefaultUserProfilePictureStream.Dispose();
		}
	}
}
