// 选择项优先，其次是待处理项，最后是整个列表。启动后冻结本批次顺序。
#include "core/batch_controller.h"
#include <numeric>
#include <utility>

std::vector<size_t> BatchController::targets(const std::vector<QueuedDocument>& documents,
                                             std::vector<size_t> selected) {
    if (!selected.empty())
        return selected;
    for (size_t i = 0; i < documents.size(); ++i)
        if (documents[i].state == DocumentState::Pending)
            selected.push_back(i);
    if (selected.empty()) {
        selected.resize(documents.size());
        std::iota(selected.begin(), selected.end(), size_t{0});
    }
    return selected;
}

bool BatchController::begin(std::vector<size_t> order) {
    if (active || order.empty())
        return false;
    order_ = std::move(order);
    position_ = 0;
    active = true;
    stopRequested = false;
    return true;
}
