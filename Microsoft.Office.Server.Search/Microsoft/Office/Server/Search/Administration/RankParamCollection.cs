using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.Search.Administration.RankingParameter" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class RankParamCollection : IEnumerable
{
	private Dictionary<string, RankingParameter> rankingParameters;

	internal Ranking parent;

	/// <summary>Gets the number of <see cref="T:Microsoft.Office.Server.Search.Administration.RankingParameter" /> objects in the collection.</summary>
	/// <returns>A 32-bit integer containing the number of RankingParameter objects in the collection.</returns>
	public int Count => rankingParameters.Count;

	/// <summary>Gets the ranking parameter at the specified index in the collection.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.RankingParameter" /> object.</returns>
	/// <param name="index">A 32-bit integer that specifies the position in the index. </param>
	public RankingParameter this[int index]
	{
		get
		{
			if (index < 0 || index >= rankingParameters.Count)
			{
				throw new IndexOutOfRangeException(index.ToString());
			}
			int num = 0;
			foreach (RankingParameter value in rankingParameters.Values)
			{
				if (num == index)
				{
					return value;
				}
				num++;
			}
			throw new IndexOutOfRangeException(num.ToString());
		}
	}

	/// <summary>Gets the specified ranking parameter from the collection of ranking parameters.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.RankingParameter" /> object.</returns>
	/// <param name="paramName">A string that specifies the ranking parameter name.</param>
	public RankingParameter this[string paramName]
	{
		get
		{
			RankingParameter value = null;
			if (paramName != null && rankingParameters.TryGetValue(paramName, out value))
			{
				return value;
			}
			return null;
		}
	}

	internal RankParamCollection(Ranking parent)
	{
		rankingParameters = new Dictionary<string, RankingParameter>(StringComparer.InvariantCultureIgnoreCase);
		this.parent = parent;
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetSchemaRankingParameters");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlDataReader sqlDataReader = parent.SqlConfig.ExecuteReader(sqlCommand);
		try
		{
			while (sqlDataReader.Read())
			{
				RankingParameter rankingParameter = new RankingParameter(this, (string)sqlDataReader["ParamName"], (float)(double)sqlDataReader["fltValue"]);
				rankingParameters.Add(rankingParameter.Name, rankingParameter);
			}
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	/// <summary>Returns an enumerator that iterates through the ranking parameters in the collection.</summary>
	/// <returns>An IEnumerator object that can be used to iterate through the collection.</returns>
	public IEnumerator GetEnumerator()
	{
		return rankingParameters.Values.GetEnumerator();
	}
}
