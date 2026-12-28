/* ====================================================================
   Licensed to the Apache Software Foundation (ASF) under one or more
   contributor license agreements.  See the NOTICE file distributed with
   this work for additional information regarding copyright ownership.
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

using NPOI.OpenXml4Net.OPC;
using NPOI.OpenXml4Net.OPC.Internal;
using NUnit.Framework;
using NUnit.Framework.Legacy;
using System;
using System.IO;
using System.Text;

namespace TestCases.OPC.Internal
{
    [TestFixture]
    public class TestMemoryPackagePartOutputStream
    {
        private OPCPackage _package;
        private MemoryPackagePart _part;

        [SetUp]
        public void SetUp()
        {
            _package = OPCPackage.Create(new MemoryStream());
            PackagePartName partName = PackagingUriHelper.CreatePartName("/test/data.bin");
            _part = (MemoryPackagePart) _package.CreatePart(partName, "application/octet-stream");
        }

        [TearDown]
        public void TearDown()
        {
            _package?.Close();
        }

        private static void AssertInvalidWrite<TException>(MemoryPackagePart part, byte[] buffer, int offset, int count)
            where TException : Exception
        {
            Assert.Throws<TException>(() =>
            {
                using MemoryPackagePartOutputStream stream = new MemoryPackagePartOutputStream(part);
                stream.Write(buffer, offset, count);
            });
        }

        private static byte[] ReadPartBytes(PackagePart part)
        {
            using Stream input = part.GetInputStream();
            using MemoryStream ms = new MemoryStream();
            input.CopyTo(ms);
            return ms.ToArray();
        }

        // Prepopulates through the production entry point; the first write into an empty part is covered separately
        private void SetContent(params byte[] data)
        {
            using Stream os = _part.GetOutputStream();
            os.Write(data, 0, data.Length);
        }

        [Test]
        public void TestStreamCapabilities()
        {
            using Stream os = _part.GetOutputStream();
            ClassicAssert.IsInstanceOf<MemoryPackagePartOutputStream>(os);
            ClassicAssert.IsFalse(os.CanRead);
            ClassicAssert.IsFalse(os.CanSeek);
            ClassicAssert.IsTrue(os.CanWrite);
        }

        [Test]
        public void TestWriteSingleBytes()
        {
            byte[] expected = Encoding.UTF8.GetBytes("Hello NPOI");
            using(MemoryPackagePartOutputStream os = new MemoryPackagePartOutputStream(_part))
            {
                // WriteByte goes through Write(byte[], int, int); Write(int) is a separate method
                for(int i = 0; i < expected.Length - 1; i++)
                {
                    os.WriteByte(expected[i]);
                }
                os.Write(expected[expected.Length - 1]);
            }

            CollectionAssert.AreEqual(expected, ReadPartBytes(_part));
        }

        [Test]
        public void TestWriteByteArrayWithOffsetAndCount()
        {
            byte[] source = Encoding.UTF8.GetBytes("Prefix_PayloadData_Suffix");
            byte[] expected = Encoding.UTF8.GetBytes("PayloadData");

            using(MemoryPackagePartOutputStream os = new MemoryPackagePartOutputStream(_part))
            {
                os.Write(source, 7, 11);
            }

            CollectionAssert.AreEqual(expected, ReadPartBytes(_part));
            ClassicAssert.AreEqual(expected.Length, _part.Size);
        }

        [Test]
        public void TestOpenAndCloseWithoutWriteKeepsContent()
        {
            SetContent(1, 2, 3);

            new MemoryPackagePartOutputStream(_part).Close();

            CollectionAssert.AreEqual(new byte[] { 1, 2, 3 }, ReadPartBytes(_part));
        }

        [Test]
        public void TestFirstWriteReplacesLongerContentWithShorter()
        {
            SetContent(1, 2, 3, 4, 5);

            SetContent(9, 8);

            CollectionAssert.AreEqual(new byte[] { 9, 8 }, ReadPartBytes(_part));
        }

        [Test]
        public void TestConsecutiveWritesAcrossFlushAreAppended()
        {
            SetContent(7, 7, 7, 7, 7);

            // concrete type, so Write(byte[]) is the method under test, not the span overload
            using(MemoryPackagePartOutputStream os = new MemoryPackagePartOutputStream(_part))
            {
                os.Write([1, 2]);
                os.Flush();
                CollectionAssert.AreEqual(new byte[] { 1, 2 }, ReadPartBytes(_part));

                os.Write([3, 4]);
                os.Write([5]);
            }

            CollectionAssert.AreEqual(new byte[] { 1, 2, 3, 4, 5 }, ReadPartBytes(_part));
        }

        [Test]
        public void TestExplicitPositionOverwrites()
        {
            using(MemoryPackagePartOutputStream os = new MemoryPackagePartOutputStream(_part))
            {
                os.Write([1, 2, 3]);
                os.Position = 0;
                os.Write([9]);
            }

            CollectionAssert.AreEqual(new byte[] { 9, 2, 3 }, ReadPartBytes(_part));
        }

        [Test]
        public void TestSetLengthAndPositionBeforeFirstWriteArePreserved()
        {
            byte[] expected = new byte[10];
            expected[5] = 9;

            using(MemoryPackagePartOutputStream os = new MemoryPackagePartOutputStream(_part))
            {
                os.SetLength(10);
                os.Position = 5;
                os.Write([9], 0, 1);
                ClassicAssert.AreEqual(6, os.Position);
            }

            CollectionAssert.AreEqual(expected, ReadPartBytes(_part));
            ClassicAssert.AreEqual(10, _part.Size);
        }

        [Test]
        public void TestSetLengthWithoutWriteReplacesContentWithZeros()
        {
            SetContent(1, 2, 3);

            using(MemoryPackagePartOutputStream os = new MemoryPackagePartOutputStream(_part))
            {
                os.SetLength(2);
            }

            CollectionAssert.AreEqual(new byte[] { 0, 0 }, ReadPartBytes(_part));
        }

        [Test]
        public void TestZeroLengthWriteKeepsContent()
        {
            SetContent(1, 2, 3);

            using(MemoryPackagePartOutputStream os = new MemoryPackagePartOutputStream(_part))
            {
                os.Write([], 0, 0);
            }

            CollectionAssert.AreEqual(new byte[] { 1, 2, 3 }, ReadPartBytes(_part));
        }

        [Test]
        public void TestZeroLengthWriteThenRealWriteStillReplacesContent()
        {
            SetContent(1, 2, 3);

            using(MemoryPackagePartOutputStream os = new MemoryPackagePartOutputStream(_part))
            {
                os.Write([], 0, 0);
                CollectionAssert.AreEqual(new byte[] { 1, 2, 3 }, ReadPartBytes(_part));

                os.Write([9]);
            }

            CollectionAssert.AreEqual(new byte[] { 9 }, ReadPartBytes(_part));
        }

        [Test]
        public void TestInvalidWriteKeepsContent()
        {
            SetContent(1, 2, 3);

            AssertInvalidWrite<ArgumentException>(_part, new byte[3], 5, 1);
            AssertInvalidWrite<ArgumentOutOfRangeException>(_part, new byte[3], -1, 1);
            AssertInvalidWrite<ArgumentOutOfRangeException>(_part, new byte[3], 0, -1);
            AssertInvalidWrite<ArgumentNullException>(_part, null!, 0, 0);

            CollectionAssert.AreEqual(new byte[] { 1, 2, 3 }, ReadPartBytes(_part));
        }

        [Test]
        public void TestFailedFirstWriteKeepsContent()
        {
            SetContent(1, 2, 3);

            Assert.Catch<Exception>(() =>
            {
                using MemoryPackagePartOutputStream os = new MemoryPackagePartOutputStream(_part);
                os.Position = int.MaxValue;
                os.Write([9], 0, 1);
            });

            CollectionAssert.AreEqual(new byte[] { 1, 2, 3 }, ReadPartBytes(_part));
        }

        [Test]
        public void TestFailedFirstSingleByteWriteKeepsContent()
        {
            SetContent(1, 2, 3);

            Assert.Catch<Exception>(() =>
            {
                using MemoryPackagePartOutputStream os = new MemoryPackagePartOutputStream(_part);
                os.Position = int.MaxValue;
                os.Write(9);
            });

            CollectionAssert.AreEqual(new byte[] { 1, 2, 3 }, ReadPartBytes(_part));
        }

        [Test]
        public void TestFailedSetLengthKeepsContent()
        {
            SetContent(1, 2, 3);

            Assert.Throws<ArgumentOutOfRangeException>(() =>
            {
                using MemoryPackagePartOutputStream os = new MemoryPackagePartOutputStream(_part);
                os.SetLength(-1);
            });

            CollectionAssert.AreEqual(new byte[] { 1, 2, 3 }, ReadPartBytes(_part));
        }
    }
}