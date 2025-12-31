using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.ApplicationPages.ClientPickerQuery;

[ClientCallableType(Name = "ClientPeoplePickerWebServiceInterface", ServerTypeId = "DE2DB963-8BAB-4fb4-8A58-611AEBC5254B")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class ClientPeoplePickerWebServiceInterface
{
	[ClientCallable]
	public static string ClientPeoplePickerSearchUser(ClientPeoplePickerQueryParameters queryParams)
	{
		if (queryParams == null)
		{
			throw new ArgumentNullException("queryParams");
		}
		if (queryParams.Web == null)
		{
			queryParams.Web = SPControl.GetContextWeb(HttpContext.Current);
		}
		ULS.SendTraceTag(1635787u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Verbose, "ClientPeoplePickerWebServiceInterface: Begin - Search user: {0}\n", queryParams.QueryString);
		List<PickerEntity> entities = ClientPeoplePicker.ClientPeoplePickerSearchUser_Client(queryParams);
		string result = ClientPeoplePicker.SerializePickerEntityListJSON(entities, queryParams);
		ULS.SendTraceTag(1635788u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Verbose, "ClientPeoplePickerWebServiceInterface: End - Search user: {0}\n", queryParams.QueryString);
		return result;
	}

	[ClientCallable]
	public static string ClientPeoplePickerResolveUser(ClientPeoplePickerQueryParameters queryParams)
	{
		if (queryParams == null)
		{
			throw new ArgumentNullException("queryParams");
		}
		if (queryParams.Web == null)
		{
			queryParams.Web = SPControl.GetContextWeb(HttpContext.Current);
		}
		ULS.SendTraceTag(1635789u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Verbose, "ClientPeoplePickerWebServiceInterface: Begin - Resolve user: {0}\n", queryParams.QueryString);
		PickerEntity pickerEntity = ClientPeoplePicker.ClientPeoplePickerResolveUser_Client(queryParams);
		if (pickerEntity == null)
		{
			pickerEntity = new PickerEntity();
			pickerEntity.IsResolved = false;
			PickerEntity pickerEntity2 = pickerEntity;
			string key = (pickerEntity.DisplayText = queryParams.QueryString);
			pickerEntity2.Key = key;
			pickerEntity.Description = SPResource.GetString("ClientPeoplePickerEntityNotFound");
		}
		string result = ClientPeoplePicker.SerializePickerEntityJSON(pickerEntity, queryParams);
		ULS.SendTraceTag(1635790u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Verbose, "ClientPeoplePickerWebServiceInterface: End - Resolve user: {0}\n", queryParams.QueryString);
		return result;
	}
}
