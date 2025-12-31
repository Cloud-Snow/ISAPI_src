namespace Microsoft.Office.Server.Search.Administration;

internal interface ISearchObjectAccessChecker
{
	bool CheckChildFarmRights(SearchObjectOwner owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight right, bool throwException);
}
