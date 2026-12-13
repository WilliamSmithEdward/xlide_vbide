using System.Buffers.Binary;
using System.Text;
using Xlide.Vbe.Core.PowerQuery;
using Xunit;

namespace Xlide.Vbe.Core.Tests.PowerQuery;

public sealed class DataMashupMetadataTests
{
    [Fact]
    public void ParseCustomXmlExtractsGroupsOrderAndParameterFlags()
    {
        const string metadataXml = """
            <?xml version="1.0" encoding="utf-8"?>
            <LocalPackageMetadataFile xmlns:xsd="http://www.w3.org/2001/XMLSchema">
              <Items>
                <Item>
                  <ItemLocation>
                    <ItemType>AllFormulas</ItemType>
                    <ItemPath></ItemPath>
                  </ItemLocation>
                  <StableEntries>
                    <Entry Type="QueryGroups" Value="s[{&quot;id&quot;:&quot;g-root&quot;,&quot;name&quot;:&quot;Staging&quot;,&quot;description&quot;:&quot;Raw sources&quot;,&quot;parentId&quot;:null,&quot;order&quot;:0},{&quot;id&quot;:&quot;g-child&quot;,&quot;name&quot;:&quot;Finance&quot;,&quot;description&quot;:&quot;&quot;,&quot;parentId&quot;:&quot;g-root&quot;,&quot;order&quot;:1}]" />
                  </StableEntries>
                </Item>
                <Item>
                  <ItemLocation>
                    <ItemType>Formula</ItemType>
                    <ItemPath>Section1/Sales%20Data</ItemPath>
                  </ItemLocation>
                  <StableEntries>
                    <Entry Type="QueryGroupID" Value="sg-child" />
                    <Entry Type="Order" Value="l2" />
                    <Entry Type="ResultType" Value="sTable" />
                  </StableEntries>
                </Item>
                <Item>
                  <ItemLocation>
                    <ItemType>Formula</ItemType>
                    <ItemPath>Section1/TaxRate</ItemPath>
                  </ItemLocation>
                  <StableEntries>
                    <Entry Type="IsParameterQuery" Value="l1" />
                    <Entry Type="Order" Value="l0" />
                  </StableEntries>
                </Item>
              </Items>
            </LocalPackageMetadataFile>
            """;

        var binary = BuildMashupPayload(metadataXml);
        var customXml = $"<DataMashup xmlns=\"{DataMashupMetadata.MashupNamespace}\">{Convert.ToBase64String(binary)}</DataMashup>";

        var snapshot = DataMashupMetadata.ParseCustomXml(customXml);

        Assert.Equal(2, snapshot.Groups.Count);
        Assert.Equal("g-root", snapshot.Groups[0].Id);
        Assert.Equal("Staging", snapshot.Groups[0].Name);
        Assert.Null(snapshot.Groups[0].ParentId);
        Assert.Equal("g-child", snapshot.Groups[1].Id);
        Assert.Equal("g-root", snapshot.Groups[1].ParentId);

        Assert.True(snapshot.Entries.TryGetValue("Sales Data", out var sales));
        Assert.Equal("g-child", sales.GroupId);
        Assert.Equal(2, sales.Order);
        Assert.False(sales.IsParameterQuery);
        Assert.Equal("Table", sales.ResultType);

        Assert.True(snapshot.Entries.TryGetValue("TaxRate", out var param));
        Assert.True(param.IsParameterQuery);
        Assert.Equal(0, param.Order);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("<not-valid")]
    [InlineData("<DataMashup>!!!not-base64!!!</DataMashup>")]
    public void ParseCustomXmlHandlesMalformedInputsGracefully(string? raw)
    {
        var snapshot = DataMashupMetadata.ParseCustomXml(raw);
        Assert.Empty(snapshot.Groups);
        Assert.Empty(snapshot.Entries);
    }

    [Fact]
    public void ParseBinaryRejectsUnknownVersionAndTruncatedBuffers()
    {
        var wrongVersion = new byte[16];
        BinaryPrimitives.WriteUInt32LittleEndian(wrongVersion, 99);
        Assert.Empty(DataMashupMetadata.ParseBinary(wrongVersion).Groups);

        Assert.Empty(DataMashupMetadata.ParseBinary([0, 0, 0]).Groups);
    }

    private static byte[] BuildMashupPayload(string metadataXml)
    {
        var packageBytes = "PK"u8.ToArray();
        var permBytes = "<Permissions />"u8.ToArray();
        var metaXmlBytes = Encoding.UTF8.GetBytes(metadataXml);

        var metaSection = new byte[8 + metaXmlBytes.Length];
        BinaryPrimitives.WriteUInt32LittleEndian(metaSection.AsSpan(0, 4), 0);
        BinaryPrimitives.WriteUInt32LittleEndian(metaSection.AsSpan(4, 4), (uint)metaXmlBytes.Length);
        metaXmlBytes.CopyTo(metaSection.AsSpan(8));

        var total = 8 + packageBytes.Length + 4 + permBytes.Length + 4 + metaSection.Length;
        var payload = new byte[total];
        var pos = 0;

        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(pos, 4), 0);
        pos += 4;
        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(pos, 4), (uint)packageBytes.Length);
        pos += 4;
        packageBytes.CopyTo(payload.AsSpan(pos));
        pos += packageBytes.Length;

        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(pos, 4), (uint)permBytes.Length);
        pos += 4;
        permBytes.CopyTo(payload.AsSpan(pos));
        pos += permBytes.Length;

        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(pos, 4), (uint)metaSection.Length);
        pos += 4;
        metaSection.CopyTo(payload.AsSpan(pos));

        return payload;
    }
}
