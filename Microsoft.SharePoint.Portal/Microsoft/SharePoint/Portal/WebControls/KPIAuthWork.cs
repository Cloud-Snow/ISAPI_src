using System;
using System.Net.Sockets;
using Microsoft.AnalysisServices.AdomdClient;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class KPIAuthWork : IAuthenticatedWorkBI
{
	internal KPIAuthWork()
	{
	}

	public object Execute(object[] args)
	{
		if (args.Length < 1)
		{
			ULS.SendTraceTag(930115445u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "There is no parameter passed into the KPIAuthWork.Execute");
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_KPIAuthGeneric_Error_Text));
		}
		KPIConsts.ODCData oDCData = (KPIConsts.ODCData)args[0];
		AdomdConnection adomdConnection = new AdomdConnection(oDCData.ConnectionString);
		try
		{
			adomdConnection.Open();
			return adomdConnection;
		}
		catch (AdomdConnectionException ex)
		{
			adomdConnection.Close();
			ULS.SendExceptionTag(946433381u, ULSCat.msoulscat_SPS_BusinessData, ex, "Cannot connect to the server provided in the connection string: {0}.", oDCData.ConnectionString);
			throw new ArgumentException(ex.Message, ex);
		}
		catch (AdomdErrorResponseException ex2)
		{
			adomdConnection.Close();
			ULS.SendExceptionTag(946433382u, ULSCat.msoulscat_SPS_BusinessData, ex2, "Cannot connect to the database provided in the connection string: {0}.", oDCData.ConnectionString);
			throw new ArgumentException(ex2.Message);
		}
		catch (SocketException ex3)
		{
			adomdConnection.Close();
			ULS.SendExceptionTag(946433383u, ULSCat.msoulscat_SPS_BusinessData, ex3, "Cannot connect to the database provided in the connection string: {0}", oDCData.ConnectionString);
			throw new ArgumentException(ex3.Message);
		}
	}
}
