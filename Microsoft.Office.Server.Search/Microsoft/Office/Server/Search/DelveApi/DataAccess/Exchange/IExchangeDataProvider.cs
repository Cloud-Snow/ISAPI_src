using System.Net.Http;
using System.Threading.Tasks;
using Microsoft.Office.Server.Search.DelveApi.DataModel;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.Exchange;

internal interface IExchangeDataProvider
{
	Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.DelveAttachment GetAttachmentById(string attachmentId);

	Task<HttpResponseMessage> GetPreviewAsync(string attachmentId);

	Task<HttpResponseMessage> GetPersonProfileImage(string userEmailAddress);

	bool RegisterDevice(DeviceRegistrationData deviceData);
}
