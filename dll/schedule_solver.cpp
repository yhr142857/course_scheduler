#include "schedule_solver.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <limits>
#include <map>
#include <queue>
#include <stdexcept>
#include <string>
#include <utility>
#include <vector>

namespace {

constexpr int32_t max_courses{200};
// A source-to-lesson edge has capacity one, so this implementation runs one
// shortest-path augmentation per lesson.  Keep the synchronous VB6 call
// responsive until the API gains progress/cancellation support.
constexpr int32_t max_total_lessons{2000};
constexpr int32_t max_candidate_edges{1000000};
constexpr int32_t max_slot_penalty{1000000};
constexpr int32_t slot_cost_default{0};
constexpr int32_t slot_cost_preferred{1};
constexpr int32_t slot_cost_avoided{2};
constexpr int32_t slot_cost_explicit{3};
constexpr int32_t regular_cost_min{10};
constexpr int32_t regular_cost_range{10};
constexpr int32_t effective_cost_offset{100};
constexpr int32_t consecutive_bonus{40};
constexpr int64_t infinity{std::numeric_limits<int64_t>::max() / 4};

uint32_t mix_seed(uint32_t value) noexcept {
    value ^= value >> 16U;
    value *= 0x7feb352dU;
    value ^= value >> 15U;
    value *= 0x846ca68bU;
    value ^= value >> 16U;
    return value;
}

int32_t effective_slot_cost(const solver_problem_header& header, const solver_course& course,
                            const int32_t slot) noexcept {
    if (course.slot_required[slot] != 0) {
        return 0;
    }
    switch (course.slot_cost_mode[slot]) {
        case slot_cost_preferred:
            return effective_cost_offset;
        case slot_cost_avoided:
            return effective_cost_offset + 30;
        case slot_cost_explicit:
            return effective_cost_offset + course.slot_penalty[slot];
        case slot_cost_default: {
            uint32_t seed{static_cast<uint32_t>(header.random_seed)};
            seed ^= static_cast<uint32_t>(course.course_id) * 0x9e3779b9U;
            seed ^= static_cast<uint32_t>(slot + 1) * 0x85ebca6bU;
            return effective_cost_offset + regular_cost_min +
                   static_cast<int32_t>(mix_seed(seed) % static_cast<uint32_t>(regular_cost_range));
        }
        default:
            return effective_cost_offset + course.slot_penalty[slot];
    }
}

int32_t reported_slot_cost(const solver_problem_header& header, const solver_course& course,
                           const int32_t slot) noexcept {
    if (course.slot_required[slot] != 0) {
        return 0;
    }
    return effective_slot_cost(header, course, slot) - effective_cost_offset;
}

void write_error(char* const buffer, const int32_t capacity, const std::string& message) noexcept {
    if (buffer == nullptr || capacity <= 0) {
        return;
    }
    const std::size_t writable{static_cast<std::size_t>(capacity - 1)};
    const std::size_t count{std::min(writable, message.size())};
    if (count > 0U) {
        std::memcpy(buffer, message.data(), count);
    }
    buffer[count] = '\0';
}

class min_cost_flow {
private:
    struct edge {
        int32_t to;
        int32_t reverse;
        int32_t capacity;
        int32_t cost;
    };

public:
    explicit min_cost_flow(const int32_t node_count) : graph_(static_cast<std::size_t>(node_count)) {}

    void add_edge(const int32_t from, const int32_t to, const int32_t capacity, const int32_t cost) {
        edge forward{to, static_cast<int32_t>(graph_[static_cast<std::size_t>(to)].size()), capacity, cost};
        edge backward{from, static_cast<int32_t>(graph_[static_cast<std::size_t>(from)].size()), 0, -cost};
        graph_[static_cast<std::size_t>(from)].push_back(forward);
        graph_[static_cast<std::size_t>(to)].push_back(backward);
    }

    std::pair<int32_t, int64_t> run(const int32_t source, const int32_t sink, const int32_t target_flow) {
        const int32_t node_count{static_cast<int32_t>(graph_.size())};
        std::vector<int64_t> potential(static_cast<std::size_t>(node_count), 0);
        std::vector<int64_t> distance(static_cast<std::size_t>(node_count));
        std::vector<int32_t> previous_node(static_cast<std::size_t>(node_count));
        std::vector<int32_t> previous_edge(static_cast<std::size_t>(node_count));
        int32_t flow{0};
        int64_t cost{0};

        while (flow < target_flow) {
            std::fill(distance.begin(), distance.end(), infinity);
            distance[static_cast<std::size_t>(source)] = 0;
            using queue_item = std::pair<int64_t, int32_t>;
            std::priority_queue<queue_item, std::vector<queue_item>, std::greater<queue_item>> queue;
            queue.push({0, source});

            while (!queue.empty()) {
                const auto [current_distance, node] = queue.top();
                queue.pop();
                if (current_distance != distance[static_cast<std::size_t>(node)]) {
                    continue;
                }
                const auto& edges{graph_[static_cast<std::size_t>(node)]};
                for (int32_t index{0}; index < static_cast<int32_t>(edges.size()); ++index) {
                    const edge& current{edges[static_cast<std::size_t>(index)]};
                    if (current.capacity <= 0) {
                        continue;
                    }
                    const int64_t next_distance{current_distance + static_cast<int64_t>(current.cost) +
                                                potential[static_cast<std::size_t>(node)] -
                                                potential[static_cast<std::size_t>(current.to)]};
                    if (next_distance < distance[static_cast<std::size_t>(current.to)]) {
                        distance[static_cast<std::size_t>(current.to)] = next_distance;
                        previous_node[static_cast<std::size_t>(current.to)] = node;
                        previous_edge[static_cast<std::size_t>(current.to)] = index;
                        queue.push({next_distance, current.to});
                    }
                }
            }

            if (distance[static_cast<std::size_t>(sink)] == infinity) {
                break;
            }
            for (int32_t node{0}; node < node_count; ++node) {
                if (distance[static_cast<std::size_t>(node)] != infinity) {
                    potential[static_cast<std::size_t>(node)] += distance[static_cast<std::size_t>(node)];
                }
            }

            int32_t augment{target_flow - flow};
            for (int32_t node{sink}; node != source; node = previous_node[static_cast<std::size_t>(node)]) {
                const edge& current{graph_[static_cast<std::size_t>(previous_node[static_cast<std::size_t>(node)])]
                                         [static_cast<std::size_t>(previous_edge[static_cast<std::size_t>(node)])]};
                augment = std::min(augment, current.capacity);
            }
            for (int32_t node{sink}; node != source; node = previous_node[static_cast<std::size_t>(node)]) {
                edge& current{graph_[static_cast<std::size_t>(previous_node[static_cast<std::size_t>(node)])]
                                  [static_cast<std::size_t>(previous_edge[static_cast<std::size_t>(node)])]};
                current.capacity -= augment;
                graph_[static_cast<std::size_t>(node)][static_cast<std::size_t>(current.reverse)].capacity += augment;
            }
            flow += augment;
            cost += static_cast<int64_t>(augment) * potential[static_cast<std::size_t>(sink)];
        }
        return {flow, cost};
    }

    const std::vector<std::vector<edge>>& graph() const noexcept { return graph_; }

private:
    std::vector<std::vector<edge>> graph_;
};

struct lesson_ref {
    int32_t course_index;
    int32_t node;
};

int32_t validate_input(const solver_problem_header& header, const solver_course* const courses,
                       const int32_t course_count, const int32_t assignment_capacity,
                       int32_t& total_lessons, int32_t& candidate_edge_count, std::string& error) {
    if (header.model_version != schedule_solver_model_version || header.course_count != course_count ||
        header.days_per_week < 1 || header.days_per_week > 7 || header.lessons_per_day < 1 ||
        header.lessons_per_day > 20 || header.active_slot_count != header.days_per_week * header.lessons_per_day ||
        header.active_slot_count > schedule_solver_max_slots || course_count < 0 || course_count > max_courses ||
        assignment_capacity < 0) {
        error = "Invalid solver header or buffer size.";
        return schedule_solver_invalid_argument;
    }
    total_lessons = 0;
    candidate_edge_count = 0;
    std::map<std::pair<int32_t, int32_t>, int32_t> required_class_slots;
    for (int32_t course_index{0}; course_index < course_count; ++course_index) {
        const solver_course& course{courses[course_index]};
        if (course.course_id <= 0 || course.class_id < 0 || course.teacher_id < 0 || course.room_id < 0 ||
            course.weekly_lesson_count < 1 || course.weekly_lesson_count > header.active_slot_count ||
            course.max_lessons_per_day < 1 || course.max_lessons_per_day > header.lessons_per_day ||
            course.prefer_consecutive < 0 || course.prefer_consecutive > 1) {
            error = "A course has an invalid ID, lesson count, or daily limit.";
            return schedule_solver_invalid_argument;
        }
        if (course.teacher_id > 0 || course.room_id > 0) {
            error = "This DLL version enforces class IDs only; teacherId and roomId must be 0.";
            return schedule_solver_unsupported_resource_model;
        }
        int32_t allowed_slot_count{0};
        int32_t required_slot_count{0};
        std::vector<int32_t> required_per_day(static_cast<std::size_t>(header.days_per_week), 0);
        for (int32_t slot{0}; slot < header.active_slot_count; ++slot) {
            if (course.slot_allowed[slot] != 0) {
                if (course.slot_penalty[slot] < 0 || course.slot_penalty[slot] > max_slot_penalty ||
                    course.slot_cost_mode[slot] < slot_cost_default ||
                    course.slot_cost_mode[slot] > slot_cost_explicit || course.slot_required[slot] < 0 ||
                    course.slot_required[slot] > 1) {
                    error = "A slot penalty is outside the supported range.";
                    return schedule_solver_invalid_argument;
                }
                ++allowed_slot_count;
                ++candidate_edge_count;
            }
            if (course.slot_required[slot] != 0) {
                if (course.slot_allowed[slot] == 0) {
                    error = "A required slot is not allowed.";
                    return schedule_solver_invalid_argument;
                }
                ++required_slot_count;
                const int32_t day{slot / header.lessons_per_day};
                ++required_per_day[static_cast<std::size_t>(day)];
                if (course.class_id > 0) {
                    const auto insertion{required_class_slots.emplace(std::make_pair(course.class_id, slot), course_index)};
                    if (!insertion.second) {
                        error = "Two courses require the same class time slot.";
                        return schedule_solver_invalid_argument;
                    }
                }
            }
        }
        if (allowed_slot_count < course.weekly_lesson_count) {
            error = "A course does not have enough allowed time slots.";
            return schedule_solver_invalid_argument;
        }
        if (required_slot_count > course.weekly_lesson_count) {
            error = "A course has more required slots than weekly lessons.";
            return schedule_solver_invalid_argument;
        }
        for (const int32_t day_count : required_per_day) {
            if (day_count > course.max_lessons_per_day) {
                error = "Required slots exceed a course daily limit.";
                return schedule_solver_invalid_argument;
            }
        }
        total_lessons += course.weekly_lesson_count;
        if (total_lessons > max_total_lessons || candidate_edge_count > max_candidate_edges) {
            error = "The model is too large for this DLL version.";
            return schedule_solver_invalid_argument;
        }
    }
    if (assignment_capacity < total_lessons) {
        error = "The assignment output buffer is too small.";
        return schedule_solver_output_too_small;
    }
    return schedule_solver_success;
}

int64_t course_objective(const solver_problem_header& header, const solver_course& course,
                         const std::vector<uint8_t>& selected) noexcept {
    int64_t objective{0};
    for (int32_t slot{0}; slot < header.active_slot_count; ++slot) {
        if (selected[static_cast<std::size_t>(slot)] != 0U) {
            objective += effective_slot_cost(header, course, slot);
        }
    }
    if (course.prefer_consecutive == 0) {
        return objective;
    }
    for (int32_t day{0}; day < header.days_per_week; ++day) {
        const int32_t day_start{day * header.lessons_per_day};
        for (int32_t lesson{0}; lesson + 1 < header.lessons_per_day; ++lesson) {
            const int32_t slot{day_start + lesson};
            if (selected[static_cast<std::size_t>(slot)] != 0U &&
                selected[static_cast<std::size_t>(slot + 1)] != 0U) {
                objective -= consecutive_bonus;
            }
        }
    }
    return objective;
}

void improve_consecutive_preferences(const solver_problem_header& header, const solver_course* const courses,
                                     const int32_t course_count,
                                     std::vector<std::vector<uint8_t>>& selected) {
    std::map<std::pair<int32_t, int32_t>, int32_t> class_slot_owner;
    std::vector<std::vector<int32_t>> daily_counts(
        static_cast<std::size_t>(course_count), std::vector<int32_t>(static_cast<std::size_t>(header.days_per_week), 0));

    for (int32_t course_index{0}; course_index < course_count; ++course_index) {
        const solver_course& course{courses[course_index]};
        for (int32_t slot{0}; slot < header.active_slot_count; ++slot) {
            if (selected[static_cast<std::size_t>(course_index)][static_cast<std::size_t>(slot)] == 0U) {
                continue;
            }
            const int32_t day{slot / header.lessons_per_day};
            ++daily_counts[static_cast<std::size_t>(course_index)][static_cast<std::size_t>(day)];
            if (course.class_id > 0) {
                class_slot_owner.emplace(std::make_pair(course.class_id, slot), course_index);
            }
        }
    }

    const int32_t maximum_iterations{course_count * header.active_slot_count};
    for (int32_t iteration{0}; iteration < maximum_iterations; ++iteration) {
        int64_t best_delta{0};
        int32_t best_course{-1};
        int32_t best_from{-1};
        int32_t best_to{-1};

        for (int32_t course_index{0}; course_index < course_count; ++course_index) {
            const solver_course& course{courses[course_index]};
            if (course.prefer_consecutive == 0) {
                continue;
            }
            std::vector<uint8_t>& course_selected{selected[static_cast<std::size_t>(course_index)]};
            const int64_t before{course_objective(header, course, course_selected)};
            for (int32_t from{0}; from < header.active_slot_count; ++from) {
                if (course_selected[static_cast<std::size_t>(from)] == 0U || course.slot_required[from] != 0) {
                    continue;
                }
                const int32_t from_day{from / header.lessons_per_day};
                for (int32_t anchor{0}; anchor < header.active_slot_count; ++anchor) {
                    if (course_selected[static_cast<std::size_t>(anchor)] == 0U) {
                        continue;
                    }
                    const int32_t day_start{(anchor / header.lessons_per_day) * header.lessons_per_day};
                    const int32_t day_end{day_start + header.lessons_per_day - 1};
                    for (const int32_t target : {anchor - 1, anchor + 1}) {
                        if (target < day_start || target > day_end || target < 0 || target >= header.active_slot_count ||
                            course_selected[static_cast<std::size_t>(target)] != 0U || course.slot_allowed[target] == 0 ||
                            course.slot_required[target] != 0) {
                            continue;
                        }
                        const int32_t target_day{target / header.lessons_per_day};
                        if (target_day != from_day &&
                            daily_counts[static_cast<std::size_t>(course_index)][static_cast<std::size_t>(target_day)] >=
                                course.max_lessons_per_day) {
                            continue;
                        }
                        if (course.class_id > 0 &&
                            class_slot_owner.find(std::make_pair(course.class_id, target)) != class_slot_owner.end()) {
                            continue;
                        }

                        course_selected[static_cast<std::size_t>(from)] = 0U;
                        course_selected[static_cast<std::size_t>(target)] = 1U;
                        const int64_t delta{course_objective(header, course, course_selected) - before};
                        course_selected[static_cast<std::size_t>(target)] = 0U;
                        course_selected[static_cast<std::size_t>(from)] = 1U;
                        if (delta < best_delta) {
                            best_delta = delta;
                            best_course = course_index;
                            best_from = from;
                            best_to = target;
                        }
                    }
                }
            }
        }

        if (best_course < 0) {
            return;
        }
        const solver_course& course{courses[best_course]};
        std::vector<uint8_t>& course_selected{selected[static_cast<std::size_t>(best_course)]};
        const int32_t from_day{best_from / header.lessons_per_day};
        const int32_t target_day{best_to / header.lessons_per_day};
        course_selected[static_cast<std::size_t>(best_from)] = 0U;
        course_selected[static_cast<std::size_t>(best_to)] = 1U;
        if (from_day != target_day) {
            --daily_counts[static_cast<std::size_t>(best_course)][static_cast<std::size_t>(from_day)];
            ++daily_counts[static_cast<std::size_t>(best_course)][static_cast<std::size_t>(target_day)];
        }
        if (course.class_id > 0) {
            class_slot_owner.erase(std::make_pair(course.class_id, best_from));
            class_slot_owner.emplace(std::make_pair(course.class_id, best_to), best_course);
        }
    }
}

}  // namespace

extern "C" SCHEDULE_SOLVER_API int32_t SCHEDULE_SOLVER_CALL solve_schedule(
    const solver_problem_header* const header, const solver_course* const courses, const int32_t course_count,
    solver_assignment* const assignments, const int32_t assignment_capacity, int32_t* const assignment_count,
    char* const error_message, const int32_t error_message_capacity) {
    if (assignment_count == nullptr) {
        write_error(error_message, error_message_capacity, "assignment_count is required.");
        return schedule_solver_invalid_argument;
    }
    *assignment_count = 0;
    if (header == nullptr || (course_count > 0 && courses == nullptr) ||
        (assignment_capacity > 0 && assignments == nullptr)) {
        write_error(error_message, error_message_capacity, "A required input or output pointer is null.");
        return schedule_solver_invalid_argument;
    }

    try {
        int32_t total_lessons{0};
        int32_t candidate_edge_count{0};
        std::string error;
        const int32_t validation_status{
            validate_input(*header, courses, course_count, assignment_capacity, total_lessons, candidate_edge_count, error)};
        if (validation_status != schedule_solver_success) {
            write_error(error_message, error_message_capacity, error);
            return validation_status;
        }
        if (total_lessons == 0) {
            write_error(error_message, error_message_capacity, "");
            return schedule_solver_success;
        }

        std::vector<std::vector<uint8_t>> selected(
            static_cast<std::size_t>(course_count),
            std::vector<uint8_t>(static_cast<std::size_t>(header->active_slot_count), 0U));
        std::vector<std::vector<int32_t>> fixed_lessons_per_day(
            static_cast<std::size_t>(course_count), std::vector<int32_t>(static_cast<std::size_t>(header->days_per_week), 0));
        std::vector<int32_t> fixed_lesson_counts(static_cast<std::size_t>(course_count), 0);
        std::map<std::pair<int32_t, int32_t>, int32_t> reserved_class_slots;
        int32_t fixed_lesson_total{0};
        for (int32_t course_index{0}; course_index < course_count; ++course_index) {
            const solver_course& course{courses[course_index]};
            for (int32_t slot{0}; slot < header->active_slot_count; ++slot) {
                if (course.slot_required[slot] == 0) {
                    continue;
                }
                selected[static_cast<std::size_t>(course_index)][static_cast<std::size_t>(slot)] = 1U;
                ++fixed_lesson_counts[static_cast<std::size_t>(course_index)];
                ++fixed_lesson_total;
                const int32_t day{slot / header->lessons_per_day};
                ++fixed_lessons_per_day[static_cast<std::size_t>(course_index)][static_cast<std::size_t>(day)];
                if (course.class_id > 0) {
                    reserved_class_slots.emplace(std::make_pair(course.class_id, slot), course_index);
                }
            }
        }
        const int32_t remaining_total_lessons{total_lessons - fixed_lesson_total};

        const int32_t lesson_start{1};
        const int32_t course_day_start{lesson_start + remaining_total_lessons};
        const int32_t course_day_count{course_count * header->days_per_week};
        const int32_t course_slot_start{course_day_start + course_day_count * 2};
        const int32_t course_slot_count{course_count * header->active_slot_count};
        const int32_t class_slot_start{course_slot_start + course_slot_count};

        std::map<std::pair<int32_t, int32_t>, int32_t> class_slot_nodes;
        int32_t next_node{class_slot_start};
        for (int32_t course_index{0}; course_index < course_count; ++course_index) {
            const solver_course& course{courses[course_index]};
            if (course.class_id <= 0) {
                continue;
            }
            for (int32_t slot{0}; slot < header->active_slot_count; ++slot) {
                if (course.slot_allowed[slot] != 0 &&
                    selected[static_cast<std::size_t>(course_index)][static_cast<std::size_t>(slot)] == 0U) {
                    const auto key{std::make_pair(course.class_id, slot)};
                    if (reserved_class_slots.find(key) != reserved_class_slots.end()) {
                        continue;
                    }
                    if (class_slot_nodes.find(key) == class_slot_nodes.end()) {
                        class_slot_nodes.emplace(key, next_node++);
                    }
                }
            }
        }
        const int32_t sink{next_node};
        min_cost_flow network{sink + 1};
        std::vector<lesson_ref> lessons;
        lessons.reserve(static_cast<std::size_t>(remaining_total_lessons));

        int32_t lesson_node{lesson_start};
        for (int32_t course_index{0}; course_index < course_count; ++course_index) {
            const solver_course& course{courses[course_index]};
            const int32_t remaining_lessons{course.weekly_lesson_count - fixed_lesson_counts[static_cast<std::size_t>(course_index)]};
            for (int32_t copy{0}; copy < remaining_lessons; ++copy) {
                network.add_edge(0, lesson_node, 1, 0);
                lessons.push_back({course_index, lesson_node});
                ++lesson_node;
            }
        }
        for (int32_t course_index{0}; course_index < course_count; ++course_index) {
            const solver_course& course{courses[course_index]};
            for (int32_t day{0}; day < header->days_per_week; ++day) {
                const int32_t day_in{course_day_start + (course_index * header->days_per_week + day) * 2};
                const int32_t day_out{day_in + 1};
                const int32_t remaining_daily_capacity{
                    course.max_lessons_per_day - fixed_lessons_per_day[static_cast<std::size_t>(course_index)][static_cast<std::size_t>(day)]};
                network.add_edge(day_in, day_out, remaining_daily_capacity, 0);
                for (int32_t slot_in_day{0}; slot_in_day < header->lessons_per_day; ++slot_in_day) {
                    const int32_t slot{day * header->lessons_per_day + slot_in_day};
                    if (course.slot_allowed[slot] == 0 ||
                        selected[static_cast<std::size_t>(course_index)][static_cast<std::size_t>(slot)] != 0U ||
                        (course.class_id > 0 &&
                         reserved_class_slots.find(std::make_pair(course.class_id, slot)) != reserved_class_slots.end())) {
                        continue;
                    }
                    const int32_t course_slot{course_slot_start + course_index * header->active_slot_count + slot};
                    network.add_edge(day_out, course_slot, 1, effective_slot_cost(*header, course, slot));
                }
            }
            for (int32_t slot{0}; slot < header->active_slot_count; ++slot) {
                if (course.slot_allowed[slot] == 0 ||
                    selected[static_cast<std::size_t>(course_index)][static_cast<std::size_t>(slot)] != 0U ||
                    (course.class_id > 0 &&
                     reserved_class_slots.find(std::make_pair(course.class_id, slot)) != reserved_class_slots.end())) {
                    continue;
                }
                const int32_t course_slot{course_slot_start + course_index * header->active_slot_count + slot};
                if (course.class_id > 0) {
                    const int32_t class_slot{class_slot_nodes.at(std::make_pair(course.class_id, slot))};
                    network.add_edge(course_slot, class_slot, 1, 0);
                } else {
                    network.add_edge(course_slot, sink, 1, 0);
                }
            }
        }
        for (const auto& item : class_slot_nodes) {
            network.add_edge(item.second, sink, 1, 0);
        }
        for (const lesson_ref& lesson : lessons) {
            for (int32_t day{0}; day < header->days_per_week; ++day) {
                const int32_t day_in{course_day_start + (lesson.course_index * header->days_per_week + day) * 2};
                network.add_edge(lesson.node, day_in, 1, 0);
            }
        }

        const auto [flow, ignored_cost]{network.run(0, sink, remaining_total_lessons)};
        static_cast<void>(ignored_cost);
        const auto& graph{network.graph()};
        for (int32_t course_index{0}; course_index < course_count; ++course_index) {
            for (int32_t slot{0}; slot < header->active_slot_count; ++slot) {
                const int32_t course_slot{course_slot_start + course_index * header->active_slot_count + slot};
                bool output_selected{false};
                for (const auto& current : graph[static_cast<std::size_t>(course_slot)]) {
                    const bool is_forward_output_edge{current.to == sink || current.to >= class_slot_start};
                    if (is_forward_output_edge && current.capacity == 0) {
                        output_selected = true;
                        break;
                    }
                }
                if (output_selected) {
                    selected[static_cast<std::size_t>(course_index)][static_cast<std::size_t>(slot)] = 1U;
                }
            }
        }
        improve_consecutive_preferences(*header, courses, course_count, selected);

        bool all_required_slots_selected{true};
        for (int32_t course_index{0}; course_index < course_count; ++course_index) {
            const solver_course& course{courses[course_index]};
            for (int32_t slot{0}; slot < header->active_slot_count; ++slot) {
                if (course.slot_required[slot] != 0 &&
                    selected[static_cast<std::size_t>(course_index)][static_cast<std::size_t>(slot)] == 0U) {
                    all_required_slots_selected = false;
                }
            }
        }

        int32_t output_index{0};
        for (int32_t course_index{0}; course_index < course_count; ++course_index) {
            const solver_course& course{courses[course_index]};
            for (int32_t slot{0}; slot < header->active_slot_count; ++slot) {
                if (selected[static_cast<std::size_t>(course_index)][static_cast<std::size_t>(slot)] != 0U) {
                    assignments[output_index] = {course.course_id, slot, reported_slot_cost(*header, course, slot)};
                    ++output_index;
                }
            }
        }
        *assignment_count = output_index;
        if (output_index != flow + fixed_lesson_total) {
            write_error(error_message, error_message_capacity, "Internal assignment extraction failed.");
            return schedule_solver_internal_error;
        }
        if (!all_required_slots_selected) {
            write_error(error_message, error_message_capacity, "Partial schedule: a required time slot could not be assigned.");
            return schedule_solver_partial_solution;
        }
        if (flow + fixed_lesson_total == total_lessons) {
            write_error(error_message, error_message_capacity, "");
            return schedule_solver_success;
        }
        write_error(error_message, error_message_capacity,
                    "Partial schedule: hard allowed/forbidden/fixed-time constraints left some lessons unassigned.");
        return schedule_solver_partial_solution;
    } catch (const std::exception& exception) {
        write_error(error_message, error_message_capacity, exception.what());
        return schedule_solver_internal_error;
    } catch (...) {
        write_error(error_message, error_message_capacity, "Unexpected internal solver error.");
        return schedule_solver_internal_error;
    }
}
