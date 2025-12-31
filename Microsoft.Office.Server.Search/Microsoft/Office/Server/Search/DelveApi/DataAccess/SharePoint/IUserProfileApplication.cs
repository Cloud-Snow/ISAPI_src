using System.Threading.Tasks;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;

internal interface IUserProfileApplication
{
	Task<bool> GetDelveSettingsFlag(int flag);

	Task<bool> SetDelveSettingsFlag(int flag, bool state);

	Task<bool> SetDelveSettingsFlags(int flags);

	Task<int> SetOfficeGraphEnabled(bool enabled);

	Task<bool> AddToPersonMru(string name, string email);

	Task<bool> GetOfficeGraphEnabled();

	Task<object> GetDelveProfileData(string userId, Microsoft.Office.Server.Search.DelveApi.ProfileDataQueryOptions options);
}
