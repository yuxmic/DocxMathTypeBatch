// Agent 的审核、独立重建和转换后重建复用桌面端的章节识别、原生编号域及 REF 更新。
#pragma once
#include "instant_options.h"

struct AgentNumberPlan {
    bool audit{},smart{},after{},linkTextReferences{};
    std::wstring format=defaultRebuildNumberFormat;

    std::string apply(const std::wstring& path)const{
        InstantOptions options{InstantAction::RebuildNumbers};
        options.recognizeHeadings=smart;
        options.numbering.format=format;
        const auto parts=numberParts(options.numbering,1);
        NumberReview review;review.audit=audit;review.linkTextReferences=linkTextReferences;
        InstantResult result;result.review=&review;
        const auto before=audit?PackageState{}:inspectPackage(path,"INPUT_PARTS");
        require(processInstantPackage(path,options,result),"NUMBERING_UNSUPPORTED");
        if(!audit){
            // 最终排版允许修改段落和域，但不允许删除或替换任何嵌入的公式、附件或图片。
            const auto saved=inspectPackage(path,"OUTPUT_PARTS");
            require(saved.equations.size()==before.equations.size(),"NUMBERING_OBJECT_COUNT_CHANGED");
            requireContains(saved.equations,before.equations,"NUMBERING_EQUATION_CHANGED");
            requireContains(saved.otherEmbeddings,before.otherEmbeddings,"NUMBERING_EMBEDDING_CHANGED");
            requireContains(saved.media,before.media,"NUMBERING_MEDIA_CHANGED");
        }
        const bool noHeadings=smart&&(parts.hasChapter||parts.hasSection)&&!review.headings&&result.changed;
        const auto status=(result.skipped||noHeadings||review.unlinked)?"PARTIAL":"COMPLETE";
        std::string json=std::string("{\"Status\":\"")+status+"\",\"Mode\":\""+(smart?"smart":"rebuild")+
            "\",\"Format\":"+quote(format)+",\"ReadOnly\":"+(audit?"true":"false")+
            ",\"Checked\":"+std::to_string(result.changed)+",\"Missing\":"+std::to_string(review.missing)+
            ",\"Manual\":"+std::to_string(review.manual)+",\"Renumbered\":"+std::to_string(review.renumbered)+
            ",\"UnknownPrevious\":"+std::to_string(review.unknown)+",\"Skipped\":"+std::to_string(result.skipped)+
            ",\"TextReferencesLinked\":"+std::to_string(review.linked)+",\"UnresolvedTextReferences\":"+std::to_string(review.unlinked)+
            ",\"References\":"+std::to_string(result.references)+",\"RecognizedHeadings\":"+std::to_string(review.headings)+
            ",\"NoMatchingHeadings\":"+(noHeadings?"true":"false")+
            ",\"ChapterBreaksInserted\":"+std::to_string(result.chapterBreaks)+",\"ChapterBreaksRemoved\":"+std::to_string(result.removedBreaks)+
            ",\"UnresolvedHeadings\":"+std::to_string(result.unresolvedHeadings)+",\"UnmappedBookmarks\":"+std::to_string(result.unmappedBookmarks)+
            ",\"DefaultStarts\":"+std::to_string(result.defaultStarts)+",\"Items\":[";
        size_t id{};
        for(const auto& row:review.rows){
            if(id)json+=",";
            json+="{\"Id\":"+std::to_string(++id)+",\"Paragraph\":"+std::to_string(row.paragraph)+
                ",\"Before\":"+quote(row.before)+",\"After\":"+quote(row.after)+",\"Status\":"+quote(row.status);
            if(!row.reason.empty())json+=",\"Reason\":"+quote(row.reason);
            json+="}";
        }
        return json+"]}";
    }
};

// 合并已有转换报告和独立编号报告，保留两个步骤各自的检查范围。
std::string addAgentNumberReport(const std::string& conversion,const std::string& numbers,
                                 const std::wstring& input,const std::wstring& output,bool audit,bool legacy);
