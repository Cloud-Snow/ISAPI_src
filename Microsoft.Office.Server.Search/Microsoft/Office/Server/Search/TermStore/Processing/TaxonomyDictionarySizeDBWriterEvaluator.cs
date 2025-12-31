using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using Microsoft.Ceres.CoreServices.Services.Logging;
using Microsoft.Ceres.Evaluation.DataModel;
using Microsoft.Ceres.Evaluation.DataModel.Types;
using Microsoft.Ceres.Evaluation.DataModel.Types.BuiltIn;
using Microsoft.Ceres.Evaluation.Processing;
using Microsoft.Ceres.Evaluation.Processing.Producers;
using Microsoft.Ceres.Evaluation.Processing.Utilities;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Search.TermStore.Operators;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.Office.Server.Search.TermStore.Processing;

internal class TaxonomyDictionarySizeDBWriterEvaluator : ProducerEvaluator<Microsoft.Office.Server.Search.TermStore.Operators.TaxonomyDictionarySizeDBWriterOperator>
{
	private sealed class TaxonomyDictionarySizeDBWriterProducer : TransformationBasedProducer<Microsoft.Office.Server.Search.TermStore.Operators.TaxonomyDictionarySizeDBWriterOperator>
	{
		private static readonly ILogWriter Logger = Logs.Get(typeof(TaxonomyDictionarySizeDBWriterProducer).Name);

		private static Dictionary<int, int> dictionaryTermCount = new Dictionary<int, int>();

		private int inLogicalDictionaryIdPos;

		protected override void Initialize(TransformationHandler handler)
		{
			inLogicalDictionaryIdPos = base.InputProperties.RecordSetType.RecordType.Position("LogicalDictionary");
			if (inLogicalDictionaryIdPos < 0)
			{
				throw new EvaluationException(string.Format(CultureInfo.InvariantCulture, "{0} field wasn't found in the record's input schema.", new object[1] { "LogicalDictionary" }));
			}
		}

		public override void Flush()
		{
			WriteToDB();
			dictionaryTermCount.Clear();
		}

		private void WriteToDB()
		{
			string connectionString = base.Operator.ConnectionString;
			string cmdText = "proc_MSS_UpdateTaxonomyDictionarySizes";
			if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.TaxonomyMinDbTrainBasedFlight))
			{
				SqlSession sqlSession = new SqlSession(connectionString);
				using SqlCommand sqlCommand = new SqlCommand(cmdText);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				DataTable dataTable = PopulateSizesTable();
				SqlParameter sqlParameter = sqlCommand.Parameters.AddWithValue("@Sizes", dataTable);
				sqlParameter.SqlDbType = SqlDbType.Structured;
				Logger.Info("Updating sizes of {0} taxonomy dictionaries in the admin database", dataTable.Rows.Count);
				sqlSession.ExecuteNonQuery(sqlCommand);
				return;
			}
			TaxonomySqlSession taxonomySqlSession = TaxonomySqlSession.ConstructDeprecatedInstance(connectionString);
			using SqlCommand sqlCommand2 = new SqlCommand(cmdText);
			sqlCommand2.CommandType = CommandType.StoredProcedure;
			DataTable dataTable2 = PopulateSizesTable();
			SqlParameter sqlParameter2 = sqlCommand2.Parameters.AddWithValue("@Sizes", dataTable2);
			sqlParameter2.SqlDbType = SqlDbType.Structured;
			Logger.Info("Updating sizes of {0} taxonomy dictionaries in the admin database", dataTable2.Rows.Count);
			taxonomySqlSession.ExecuteNonQuery(sqlCommand2);
		}

		private DataTable PopulateSizesTable()
		{
			DataTable dataTable = new DataTable();
			dataTable.Columns.Add("Id", Type.GetType("System.Int32"));
			dataTable.Columns.Add("CompiledTermsCount", Type.GetType("System.Int32"));
			foreach (KeyValuePair<int, int> item in dictionaryTermCount)
			{
				if (Logger.IsVerboseEnabled())
				{
					Logger.Verbose("Seen {0} terms for taxonomy dictionary {1}", item.Key, item.Value);
				}
				DataRow dataRow = dataTable.NewRow();
				dataRow[0] = item.Key;
				dataRow[1] = item.Value;
				dataTable.Rows.Add(dataRow);
			}
			return dataTable;
		}

		public override void ProcessRecordCore(IRecord record)
		{
			int? nullableInt32Value = ((IInt32Field)record[inLogicalDictionaryIdPos]).NullableInt32Value;
			if (nullableInt32Value.HasValue)
			{
				int value = nullableInt32Value.Value;
				if (dictionaryTermCount.TryGetValue(value, out var value2))
				{
					dictionaryTermCount[value] = value2 + 1;
				}
				else
				{
					dictionaryTermCount.Add(value, 1);
				}
				SetNextRecord();
			}
		}
	}

	protected override IRecordProducer GetProducer(Microsoft.Office.Server.Search.TermStore.Operators.TaxonomyDictionarySizeDBWriterOperator op, IRecordSetTypeDescriptor type, IEvaluationContext context)
	{
		return new TaxonomyDictionarySizeDBWriterProducer();
	}
}
