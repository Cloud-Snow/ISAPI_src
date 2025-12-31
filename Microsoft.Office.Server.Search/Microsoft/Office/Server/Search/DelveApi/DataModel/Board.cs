using System.Collections.Generic;
using System.ComponentModel.DataAnnotations;
using System.Linq;
using System.Net;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel;

[DataContract]
internal sealed class Board : IVersionable<Microsoft.Office.Server.Search.DelveApi.DataModel.Board>
{
	[DataMember]
	[Key]
	public string Name { get; set; }

	[DataMember]
	public IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> Items { get; set; }

	public Microsoft.Office.Server.Search.DelveApi.DataModel.Board ToVersion(int version)
	{
		if (version == 1)
		{
			return this;
		}
		if (version >= 1 && version < 1)
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.Board board = new Microsoft.Office.Server.Search.DelveApi.DataModel.Board();
			board.Name = Name;
			board.Items = Items.Select((Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem x) => x.ToVersion(version)).ToList();
			return board;
		}
		throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UnsupportedVersionRequested, "Unsupported version requested.", HttpStatusCode.NotAcceptable);
	}
}
