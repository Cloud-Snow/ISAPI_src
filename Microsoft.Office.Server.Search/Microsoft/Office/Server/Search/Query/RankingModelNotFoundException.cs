using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class RankingModelNotFoundException : SearchQueryException, ISerializable
{
	private string m_strRankingModelId;

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string RankingModelId => m_strRankingModelId;

	internal RankingModelNotFoundException(string strRankingModelId)
		: this(strRankingModelId, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_RankingModelNotFoundExceptionMsg_Error))
	{
	}

	internal RankingModelNotFoundException(string strRankingModelId, Exception innerEx)
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_RankingModelNotFoundExceptionMsg_Error), innerEx)
	{
		m_strRankingModelId = strRankingModelId;
	}

	internal RankingModelNotFoundException(string strRankingModelId, string strMessage)
		: base(strMessage)
	{
		m_strRankingModelId = strRankingModelId;
	}

	internal RankingModelNotFoundException(string strRankingModelId, string strMessage, Exception innerEx)
		: base(strMessage, innerEx)
	{
		m_strRankingModelId = strRankingModelId;
	}

	private RankingModelNotFoundException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		m_strRankingModelId = (string)info.GetValue("rankingmodelid", typeof(string));
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	[SecurityPermission(SecurityAction.LinkDemand, Flags = SecurityPermissionFlag.SerializationFormatter)]
	void ISerializable.GetObjectData(SerializationInfo info, StreamingContext context)
	{
		info.AddValue("rankingmodelid", m_strRankingModelId);
		base.GetObjectData(info, context);
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public override string ToString()
	{
		if (m_strRankingModelId == null)
		{
			return base.ToString();
		}
		return m_strRankingModelId;
	}
}
