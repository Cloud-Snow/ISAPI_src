using System.Collections.Generic;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities;

internal class AadGraphSubscribedSkus
{
	[DataMember(Name = "odata.metadata")]
	public string ODataMetaData { get; set; }

	[DataMember(Name = "value")]
	public List<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphSubscribedSku> Skus { get; set; }
}
