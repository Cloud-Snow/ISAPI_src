using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;

[DataContract]
internal enum ActivityType
{
	none,
	modified,
	liked,
	viewed,
	sent,
	trendingInTenant
}
