using System;
using System.Threading.Tasks;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Praise;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;

internal interface IPraiseDataSource : IDisposable
{
	Task<Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem[]> GetPraiseAsync(string userName, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseDirection direction, DateTime? startDate, DateTime? endDate);

	Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem PostPraise(string userName, int? badgeId, string message, bool? skipEmailNotification);

	Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem SetPraiseLikeUnlike(Guid praiseId, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseLikeChange like);
}
