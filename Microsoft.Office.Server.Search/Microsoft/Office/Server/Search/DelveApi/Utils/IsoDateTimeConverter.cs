using System;
using System.Globalization;
using Newtonsoft.Json;
using Newtonsoft.Json.Converters;

namespace Microsoft.Office.Server.Search.DelveApi.Utils;

internal sealed class IsoDateTimeConverter : DateTimeConverterBase
{
	public override object ReadJson(JsonReader reader, Type objectType, object existingValue, JsonSerializer serializer)
	{
		if (reader.TokenType == JsonToken.Null)
		{
			return default(DateTime);
		}
		try
		{
			if (reader.TokenType == JsonToken.String)
			{
				return DateTime.Parse((string)reader.Value, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal);
			}
			if (reader.TokenType == JsonToken.Integer)
			{
				return new DateTime((long)reader.Value, DateTimeKind.Utc);
			}
		}
		catch (Exception innerException)
		{
			throw new JsonSerializationException($"Error converting value {reader.Value} to DateTime", innerException);
		}
		throw new JsonSerializationException($"Invalid token type {reader.TokenType} for DateTime");
	}

	public override void WriteJson(JsonWriter writer, object value, JsonSerializer serializer)
	{
		if (value == null)
		{
			writer.WriteNull();
			return;
		}
		DateFormatHandling dateFormatHandling = writer.DateFormatHandling;
		writer.DateFormatHandling = DateFormatHandling.IsoDateFormat;
		DateTime value2 = (DateTime)value;
		DateTime value3 = DateTime.SpecifyKind(value2, DateTimeKind.Utc);
		writer.WriteValue(value3);
		writer.DateFormatHandling = dateFormatHandling;
	}
}
