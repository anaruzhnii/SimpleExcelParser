using BenchmarkDotNet.Running;
using SimpleExcelParser.Benchmark;

#if DEBUG

var benchmarkClass = new BenchmarkClass();
benchmarkClass.GlobalSetup();
benchmarkClass.ParseRowsByExcelDataReader();
benchmarkClass.GlobalCleanup();

#else

BenchmarkRunner.Run<BenchmarkClass>(args: args);

#endif