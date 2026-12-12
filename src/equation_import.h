// 正文、额外位置和极速包转换共用的厂商公式导入。
#pragma once
#include "tex_mathml.h"
#include "ultra_assets.h"

// 对照实际写入对象后译出的 MathML。只检查输入中明确存在的结构，不比较两种语法的字符串。
struct FormulaStructure {
    size_t fractions{},roots{},tables{},subscripts{},superscripts{};
    bool empty() const {return !fractions&&!roots&&!tables&&!subscripts&&!superscripts;}
    bool contains(const FormulaStructure& expected) const {
        return fractions>=expected.fractions&&roots>=expected.roots&&tables>=expected.tables&&
               subscripts>=expected.subscripts&&superscripts>=expected.superscripts;
    }
};

inline FormulaStructure texStructure(std::wstring_view input){
    FormulaStructure result;
    for(size_t i=0;i<input.size();++i){
        if(input[i]==L'\\'){
            size_t end=i+1;
            while(end<input.size()&&iswalpha(input[end]))++end;
            if(end==i+1){++i;continue;}
            const auto command=input.substr(i+1,end-i-1);
            if(command==L"frac"||command==L"dfrac"||command==L"tfrac")++result.fractions;
            else if(command==L"sqrt")++result.roots;
            else if(command==L"text"||command==L"mbox"||command==L"operatorname"){
                // 文字参数可以含变量名，例如 \text{bus_id}，下划线不表示下标。
                auto pos=input.find_first_not_of(L" \t*",end);
                if(pos!=input.npos&&input[pos]==L'{'){
                    size_t depth=1;
                    while(++pos<input.size()){
                        if(input[pos]==L'\\'){++pos;continue;}
                        if(input[pos]==L'{')++depth;
                        if(input[pos]==L'}'&&!--depth)break;
                    }
                    i=pos;continue;
                }
            }
            else if(command==L"begin"){
                const auto close=input.find(L'}',end);
                if(close!=input.npos&&input[end]==L'{'){
                    const auto kind=input.substr(end+1,close-end-1);
                    const auto limit=input.find(L"\\end{",close);
                    if((kind==L"array"||kind==L"cases"||kind.find(L"matrix")!=input.npos)&&
                       (input.find(L'&',close)<limit||input.find(L"\\\\",close)<limit))++result.tables;
                }
            }
            i=end-1;
        }else if(input[i]==L'_'||input[i]==L'^'){
            // 限于直接写出的字母和数字，撇号、重音和空脚本可被合法折叠。
            auto arg=input.find_first_not_of(L" \t{",i+1);
            if(arg!=input.npos&&iswalnum(input[arg])){
                if(input[i]==L'_')++result.subscripts;else ++result.superscripts;
            }
        }
    }
    return result;
}

inline FormulaStructure mathmlStructure(const std::wstring& xml,std::wstring_view tex={}){
    auto doc=xmlDocument(xml);
    const auto count=[&](const wchar_t* path){
        ComPtr<IXMLDOMNodeList> list;long size{};
        check(doc->selectNodes(Value(path).v.bstrVal,&list),"Select MathML structures");
        check(list->get_length(&size),"Count MathML structures");return static_cast<size_t>(size);
    };
    if(!tex.empty()){
        ComPtr<IXMLDOMNodeList> texts;
        check(doc->selectNodes(Value(L"//*[local-name()='mtext']").v.bstrVal,&texts),"Read imported command text");
        ComPtr<IXMLDOMNode> node;
        while(texts->nextNode(node.ReleaseAndGetAddressOf())==S_OK&&node){
            Value textValue;textValue.v.vt=VT_BSTR;check(node->get_text(&textValue.v.bstrVal),"Read imported text");
            const std::wstring_view value=textValue.v.bstrVal?textValue.v.bstrVal:L"";
            for(auto at=value.find(L'\\');at!=value.npos;at=value.find(L'\\',at+1)){
                size_t end=at+1;while(end<value.size()&&iswalpha(value[end]))++end;
                if(end>at+1)require(tex.find(value.substr(at,end-at))==tex.npos,"UNPARSED_TEX_COMMAND");
            }
        }
    }
    return {count(L"//*[local-name()='mfrac']"),count(L"//*[local-name()='msqrt' or local-name()='mroot']"),
            count(L"//*[local-name()='mtable']"),
            count(L"//*[local-name()='msub' or local-name()='msubsup' or local-name()='munder' or local-name()='munderover' or local-name()='mmultiscripts']"),
            count(L"//*[local-name()='msup' or local-name()='msubsup' or local-name()='mover' or local-name()='munderover' or local-name()='mmultiscripts']")};
}

inline void verifyImportedStructure(MathTypeApi& api,const std::vector<unsigned char>& native,
                                    const std::wstring& input,bool mathml){
    if(!mathml&&input.find_first_of(L"\\^_")==std::wstring::npos)return;
    const auto expected=mathml?mathmlStructure(input):texStructure(input);
    if(mathml&&expected.empty())return;
    const auto xml=exportNativeTex(api,native,"MathML2 (namespace attr).tdl");
    const auto actual=mathmlStructure(std::wstring(xml.begin(),xml.end()),mathml?std::wstring_view():std::wstring_view(input));
    require(actual.contains(expected),"IMPORTED_STRUCTURE_MISSING");
}

inline std::wstring mathmlFromTex(MathTypeApi& api,const std::wstring& input,bool display,
                                 const std::vector<TexMathMLFix>& fixes,ConversionTimings& timings) {
    // 厂商导入会追加内容，标记只能写入独立的临时对象，不能写进成品。
    EquationHost scratch(timings);
    require(input.size()<=LONG_MAX&&api.write(scratch.object.Get(),1,input.c_str(),static_cast<long>(input.size()))==0,
            "UNSUPPORTED_TEX_MATHML_COMPATIBILITY");
    const auto exported=exportNativeTex(api,readNative(api,scratch.object.Get()),"MathML2 (namespace attr).tdl");
    require(std::all_of(exported.begin(),exported.end(),[](unsigned char c){return c<128;}),"UNSUPPORTED_TEX_MATHML_COMPATIBILITY");
    const std::wstring xml(exported.begin(),exported.end());
    require(mathmlStructure(xml,input).contains(texStructure(input)),"IMPORTED_STRUCTURE_MISSING");
    return compatibleTexMathML(xml,fixes,display);
}
