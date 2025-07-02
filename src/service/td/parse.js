**
* Тестування всіх парсерів
*/
function test_myParsers() {
    Logger.log(_parseRowRange("279:283"));               // {start:279, end:283, rows:[279,280,281,282,283]}
    Logger.log(_parseBlockRanges("[E:G;J:L]"));          // {ranges:[[5,7],[10,12]]}
    Logger.log(_parseIgnoredHeaders('["Name","Type"]')); // {headers:["Name","Type"]}
}