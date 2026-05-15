using System;
using System.Text.Json;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using System.Text.Json.Serialization;

namespace MobileScraperApi.Helper
{
    public class ObjectToStringConverter : JsonConverter<string>
    {
        public override string Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options)
        {
            // If it's already a string → return directly
            if (reader.TokenType == JsonTokenType.String)
            {
                return reader.GetString();
            }

            // If it's an object/array → convert raw JSON to string
            using (JsonDocument doc = JsonDocument.ParseValue(ref reader))
            {
                return doc.RootElement.GetRawText();
            }
        }

        public override void Write(Utf8JsonWriter writer, string value, JsonSerializerOptions options)
        {
            // Write as raw string
            writer.WriteStringValue(value);
        }
    }
}
