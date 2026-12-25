
/* ====================================================================
   Licensed to the Apache Software Foundation (ASF) under one or more
   contributor license agreements.  See the NOTICE file distributed with
   this work for Additional information regarding copyright ownership.
   The ASF licenses this file to You under the Apache License, Version 2.0
   (the "License"); you may not use this file except in compliance with
   the License.  You may obtain a copy of the License at

       http://www.apache.org/licenses/LICENSE-2.0

   Unless required by applicable law or agreed to in writing, software
   distributed under the License is distributed on an "AS IS" BASIS,
   WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
   See the License for the specific language governing permissions and
   limitations under the License.
==================================================================== */

namespace TestCases.DDF
{

    using System;
    using System.Text;
    using System.Collections.Generic;
    using System.IO;

    using NUnit.Framework;using NUnit.Framework.Legacy;
    using NPOI.DDF;
    using NPOI.Util;

    [TestFixture]
    public class TestEscherBSERecord
    {
        [Test]
        public void TestFillFields()
        {
            String data = "01 00 00 00 24 00 00 00 05 05 01 02 03 04 " +
                    " 05 06 07 08 09 0A 0B 0C 0D 0E 0F 00 01 00 00 00 " +
                    " 00 00 02 00 00 00 03 00 00 00 04 05 06 07";
            EscherBSERecord r = new EscherBSERecord();
            int bytesWritten = r.FillFields(HexRead.ReadFromString(data), 0, new DefaultEscherRecordFactory());
            ClassicAssert.AreEqual(44, bytesWritten);
            ClassicAssert.AreEqual((short)0x0001, r.Options);
            ClassicAssert.AreEqual(EscherBSERecord.BT_JPEG, r.BlipTypeWin32);
            ClassicAssert.AreEqual(EscherBSERecord.BT_JPEG, r.BlipTypeMacOS);
            ClassicAssert.AreEqual("[01, 02, 03, 04, 05, 06, 07, 08, 09, 0A, 0B, 0C, 0D, 0E, 0F, 00]", HexDump.ToHex(r.UID));
            ClassicAssert.AreEqual((short)1, r.Tag);
            ClassicAssert.AreEqual(2, r.Ref);
            ClassicAssert.AreEqual(3, r.Offset);
            ClassicAssert.AreEqual((byte)4, r.Usage);
            ClassicAssert.AreEqual((byte)5, r.Name);
            ClassicAssert.AreEqual((byte)6, r.Unused2);
            ClassicAssert.AreEqual((byte)7, r.Unused3);
            ClassicAssert.AreEqual(0, r.RemainingData.Length);
        }
        [Test]
        public void TestSerialize()
        {
            EscherBSERecord r = CreateRecord();

            byte[] data = new byte[8 + 36];
            int bytesWritten = r.Serialize(0, data);
            ClassicAssert.AreEqual(44, bytesWritten);
            ClassicAssert.AreEqual("[01, 00, 00, 00, 24, 00, 00, 00, 05, 05, 01, 02, 03, 04, " +
                    "05, 06, 07, 08, 09, 0A, 0B, 0C, 0D, 0E, 0F, 00, 01, 00, 00, 00, " +
                    "00, 00, 02, 00, 00, 00, 03, 00, 00, 00, 04, 05, 06, 07]",
                    HexDump.ToHex(data));

        }

        private EscherBSERecord CreateRecord()
        {
            EscherBSERecord r = new EscherBSERecord();
            r.Options=(short)0x0001;
            r.BlipTypeWin32=EscherBSERecord.BT_JPEG;
            r.BlipTypeMacOS=EscherBSERecord.BT_JPEG;
            r.UID=HexRead.ReadFromString("01 02 03 04 05 06 07 08 09 0A 0B 0C 0D 0E 0F 00");
            r.Tag=(short)1;
            r.Ref=2;
            r.Offset=3;
            r.Usage=(byte)4;
            r.Name=(byte)5;
            r.Unused2=(byte)6;
            r.Unused3=(byte)7;
            r.RemainingData=new byte[0];
            return r;

        }
        [Test]
        public void TestToString()
        {
            EscherBSERecord record = CreateRecord();
            String nl = Environment.NewLine;
            ClassicAssert.AreEqual("EscherBSERecord:" + nl +
                    "  RecordId: 0xF007" + nl +
                    "  Version: 0x0001" + '\n' +
                    "  Instance: 0x0000" + '\n' +
                    "  BlipTypeWin32: 5" + nl +
                    "  BlipTypeMacOS: 5" + nl +
                    "  SUID: [01, 02, 03, 04, 05, 06, 07, 08, 09, 0A, 0B, 0C, 0D, 0E, 0F, 00]" + nl +
                    "  Tag: 1" + nl +
                    "  Size: 0" + nl +
                    "  Ref: 2" + nl +
                    "  Offset: 3" + nl +
                    "  Usage: 4" + nl +
                    "  Name: 5" + nl +
                    "  Unused2: 6" + nl +
                    "  Unused3: 7" + nl +
                    "  blipRecord: null" + nl +
                    "  Extra Data:" + nl +
                    "No Data" + nl
                    , record.ToString());
        }

        // Mirrors TestEscherBSERecord.fillFieldsReturnsBytesConsumedNotReconstructedSize,
        // added in Apache POI by PR #1105.
        [Test]
        public void FillFieldsReturnsBytesConsumedNotReconstructedSize()
        {
            const int blipBodyLen = 16 + 4 + 16 + 8 + 4 + 1 + 1 + 10; // = 60 declared bytes after the header
            const int cbSave = 30;                                    // overstated: only 10 picture bytes declared
            const int trailing = 20;                                  // BSE remaining data
            const int bseBodyLen = 36 + (8 + blipBodyLen) + trailing; // = 124

            byte[] data = new byte[8 + bseBodyLen];                   // = 132
            int pos = 0;

            // BSE header
            LittleEndian.PutShort(data, pos, unchecked((short)0x0002)); pos += 2; // options
            LittleEndian.PutShort(data, pos, EscherBSERecord.RECORD_ID); pos += 2; // 0xF007
            LittleEndian.PutInt(data, pos, bseBodyLen); pos += 4;
            pos += 36; // fixed BSE fields, content irrelevant here

            // Embedded metafile (WMF) blip
            LittleEndian.PutShort(data, pos, unchecked((short)0x2160)); pos += 2; // options
            LittleEndian.PutShort(data, pos, EscherMetafileBlip.RECORD_ID_WMF); pos += 2; // 0xF01B
            LittleEndian.PutInt(data, pos, blipBodyLen); pos += 4;
            pos += 16;                                  // UID
            LittleEndian.PutInt(data, pos, 0); pos += 4; // cb (uncompressed size)
            pos += 16;                                  // bounds
            pos += 8;                                   // point size
            LittleEndian.PutInt(data, pos, cbSave); pos += 4;
            data[pos++] = 0xFE;                         // compression: none
            data[pos++] = 0xFE;                         // filter
            // the 10 declared picture bytes and the 20 trailing bytes stay zero

            EscherBSERecord r = new EscherBSERecord();
            int bytesWritten = r.FillFields(data, 0, new DefaultEscherRecordFactory());

            ClassicAssert.AreEqual(8 + bseBodyLen, bytesWritten,
                "BSE must report its declared on-disk length, not the blip's reconstructed size");
        }

    }
}
