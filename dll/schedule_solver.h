#ifndef SCHEDULE_SOLVER_H
#define SCHEDULE_SOLVER_H

#include <stdint.h>

#if defined(_WIN32)
#define SCHEDULE_SOLVER_API __declspec(dllexport)
#define SCHEDULE_SOLVER_CALL __stdcall
#else
#define SCHEDULE_SOLVER_API
#define SCHEDULE_SOLVER_CALL
#endif

enum {
    schedule_solver_max_slots = 140,
    schedule_solver_model_version = 2,
    schedule_solver_success = 0,
    schedule_solver_partial_solution = 1,
    schedule_solver_invalid_argument = -1,
    schedule_solver_output_too_small = -2,
    schedule_solver_unsupported_resource_model = -3,
    schedule_solver_internal_error = -4
};

#pragma pack(push, 4)

typedef struct solver_problem_header {
    int32_t model_version;
    int32_t course_count;
    int32_t days_per_week;
    int32_t lessons_per_day;
    int32_t active_slot_count;
    int32_t random_seed;
} solver_problem_header;

typedef struct solver_course {
    int32_t course_id;
    int32_t teacher_id;
    int32_t class_id;
    int32_t room_id;
    int32_t weekly_lesson_count;
    int32_t max_lessons_per_day;
    int32_t prefer_consecutive;
    int32_t slot_allowed[schedule_solver_max_slots];
    int32_t slot_penalty[schedule_solver_max_slots];
    int32_t slot_cost_mode[schedule_solver_max_slots];
    int32_t slot_required[schedule_solver_max_slots];
} solver_course;

typedef struct solver_assignment {
    int32_t course_id;
    int32_t slot_index;
    int32_t cost;
} solver_assignment;

#pragma pack(pop)

#ifdef __cplusplus
static_assert(sizeof(solver_problem_header) == 24, "VB6 header ABI changed");
static_assert(sizeof(solver_course) == 2268, "VB6 course ABI changed");
static_assert(sizeof(solver_assignment) == 12, "VB6 assignment ABI changed");
extern "C" {
#endif

// All input and output pointers refer to caller-owned contiguous buffers.
// The function never retains them and never lets a C++ exception escape.
SCHEDULE_SOLVER_API int32_t SCHEDULE_SOLVER_CALL solve_schedule(
    const solver_problem_header* header,
    const solver_course* courses,
    int32_t course_count,
    solver_assignment* assignments,
    int32_t assignment_capacity,
    int32_t* assignment_count,
    char* error_message,
    int32_t error_message_capacity);

#ifdef __cplusplus
}
#endif

#endif  // SCHEDULE_SOLVER_H
