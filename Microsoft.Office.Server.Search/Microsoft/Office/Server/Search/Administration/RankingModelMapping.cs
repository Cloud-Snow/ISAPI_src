using System;
using System.Data;

namespace Microsoft.Office.Server.Search.Administration;

internal class RankingModelMapping
{
	private Guid modelId;

	private Guid internalModelId;

	private SearchObjectOwner owner;

	private bool isDefault;

	private static readonly Microsoft.Office.Server.Search.Administration.MemberDescription<Microsoft.Office.Server.Search.Administration.RankingModelMapping> ModelIdField = new Microsoft.Office.Server.Search.Administration.MemberDescription<Microsoft.Office.Server.Search.Administration.RankingModelMapping>("ModelId", SqlDbType.UniqueIdentifier, nullable: false, (Microsoft.Office.Server.Search.Administration.RankingModelMapping rm) => rm.modelId, null);

	private static readonly Microsoft.Office.Server.Search.Administration.MemberDescription<Microsoft.Office.Server.Search.Administration.RankingModelMapping> InternalModelIdField = new Microsoft.Office.Server.Search.Administration.MemberDescription<Microsoft.Office.Server.Search.Administration.RankingModelMapping>("InternalModelId", SqlDbType.UniqueIdentifier, nullable: false, (Microsoft.Office.Server.Search.Administration.RankingModelMapping rm) => rm.internalModelId, null);

	private static readonly Microsoft.Office.Server.Search.Administration.MemberDescription<Microsoft.Office.Server.Search.Administration.RankingModelMapping> IsDefaultField = new Microsoft.Office.Server.Search.Administration.MemberDescription<Microsoft.Office.Server.Search.Administration.RankingModelMapping>("IsDefault", SqlDbType.Bit, nullable: false, (Microsoft.Office.Server.Search.Administration.RankingModelMapping rm) => rm.isDefault, null);

	public Guid ModelId => modelId;

	public Guid InternalModelId => internalModelId;

	public SearchObjectOwner Owner => owner;

	public bool IsDefault => isDefault;

	internal RankingModelMapping(IDataReader reader)
	{
		modelId = ModelIdField.Read<Guid>(reader);
		internalModelId = InternalModelIdField.Read<Guid>(reader);
		owner = new SearchObjectOwner(reader);
		isDefault = IsDefaultField.Read<bool>(reader);
	}
}
