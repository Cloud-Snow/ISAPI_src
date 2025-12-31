using System.Data;
using System.Data.SqlClient;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Taxonomy.Internal;

internal class TaxonomySqlSession : SqlSession
{
	private readonly TaxonomyDatabaseConnectionType connectionType;

	internal TaxonomySqlSession(TaxonomyDatabaseAdapterBase databaseAdapter, TaxonomyDatabaseConnectionType connectionType)
		: base(databaseAdapter.GetConnectionString(connectionType))
	{
		this.connectionType = connectionType;
	}

	private TaxonomySqlSession(string connectionString)
		: base(connectionString)
	{
		connectionType = TaxonomyDatabaseConnectionType.ReadCommitted;
	}

	internal static TaxonomySqlSession ConstructDeprecatedInstance(string connectionString)
	{
		return new TaxonomySqlSession(connectionString);
	}

	protected override SqlConnection OpenConnection()
	{
		SqlConnection sqlConnection = base.OpenConnection();
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.TaxonomySqlSnapshotIsolation) && !SPFarm.Local.ServerDebugFlags.Contains(50002) && connectionType == TaxonomyDatabaseConnectionType.SnapshotIsolation)
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("Taxonomy Snapshot Isolation", TaggingUtilities.ReserveTag(8399051u), TaggingUtilities.ReserveTag(8399052u), TaggingUtilities.ReserveTag(8399053u));
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				sqlCommand.Connection = sqlConnection;
				sqlCommand.CommandText = "SET TRANSACTION ISOLATION LEVEL SNAPSHOT";
				sqlCommand.CommandType = CommandType.Text;
				sqlCommand.ExecuteNonQuery();
			}
			sPReliabilityMonitor.Success();
		}
		return sqlConnection;
	}

	internal new int ExecuteNonQuery(SqlCommand command)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("Taxonomy SqlSession.ExecuteNonQuery", TaggingUtilities.ReserveTag(7632277u), TaggingUtilities.ReserveTag(7632278u), TaggingUtilities.ReserveTag(7632279u));
		try
		{
			using (new SPMonitoredScope("Taxonomy ExecuteNonQuery: " + command.CommandText))
			{
				int result = base.ExecuteNonQuery(command);
				sPReliabilityMonitor.Success();
				return result;
			}
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1647930980u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Sql exception: ErrorNumber: {0} - Message: {1} {2}", ex.Number, ex.Message, ex.ToString());
			if (SqlErrorConverter.IsUnexpectedError(ex))
			{
				ULS.SendTraceTag(4814284u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Unexpected SQL Error: " + ex);
			}
			MonitorSqlException(ex, sPReliabilityMonitor);
			throw new TermStoreOperationException(SqlErrorConverter.MapErrorMessage(ex.Message), ex);
		}
	}

	internal new SqlDataReader ExecuteReader(SqlCommand command)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("Taxonomy SqlSession.ExecuteReader", TaggingUtilities.ReserveTag(7632280u), TaggingUtilities.ReserveTag(7632281u), TaggingUtilities.ReserveTag(7632282u));
		try
		{
			using (new SPMonitoredScope("Taxonomy ExecuteReader: " + command.CommandText))
			{
				SqlDataReader result = base.ExecuteReader(command);
				sPReliabilityMonitor.Success();
				return result;
			}
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1647930981u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Sql exception: ErrorNumber: {0} - Message: {1} {2}", ex.Number, ex.Message, ex.ToString());
			if (SqlErrorConverter.IsUnexpectedError(ex))
			{
				ULS.SendTraceTag(4814285u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Unexpected SQL Error: " + ex);
			}
			MonitorSqlException(ex, sPReliabilityMonitor);
			throw new TermStoreOperationException(SqlErrorConverter.MapErrorMessage(ex.Message), ex);
		}
	}

	private static void MonitorSqlException(SqlException se, SPReliabilityMonitor monitor)
	{
		switch (se.Number)
		{
		case 4060:
			monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7632283u), se);
			break;
		case 102:
			monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7632284u), se);
			break;
		case 3906:
			monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7632285u), se);
			break;
		case 2601:
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7632286u), se);
			break;
		case 2627:
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7632287u), se);
			break;
		default:
			monitor.UnexpectedFailure(se);
			break;
		}
	}
}
