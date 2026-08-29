#include <iostream>
#include <unordered_map>
#include <set>
// using namespace std;

#include "OpenXLSX/OpenXLSX.hpp"

/*
ID	age	gender	height
n2322	11	男	170
n2323	12	男	171
n2324	13	男	123.4
n2325	14	女	173
n2326	15	女	174
n2327	16	男	175
n2328	17	男	176
n2329	18	男	177
n2330	19	女	178
n2331	20	男	179
n2332	21	男	180
n2333	22	女	181
n2334	23	男	182
n2335	24	男	183
n2336	25	男	184
n2337	26	女	185
n2338	27	男	186
n2339	28	男	187
n2340	29	男	188

filtered

ID	age	gender	height
n2332	21	男	180
n2334	23	男	182
n2335	24	男	183
n2336	25	男	184
n2338	27	男	186
n2339	28	男	187
n2340	29	男	188


*/

int main(void)
{
    OpenXLSX::XLDocument doc;
    doc.open("./test.xlsx");
    if (doc.isOpen())
    {
        OpenXLSX::XLWorksheet sheet = doc.workbook().worksheet("Sheet1");

        int n = 0;
        std::cout << "Enter 1 to set autofilter, 2 to delete autofilter: ";
        std::cin >> n;
        if (n == 1)
        {
            sheet.setAutoFilter({"B", "C"}, [](std::unordered_map<std::string, std::string> rowData)
                                { return std::stoi(rowData["B"]) > 20 && rowData["C"] == "男"; });
        }
        else if (n == 2)
        {
            sheet.deleteAutoFilter();
        }

        doc.save();
        doc.close();
    }

    return 0;
}