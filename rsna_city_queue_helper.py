import re
import time
from collections import deque
from typing import Callable, Dict, Iterable, List, Optional, Tuple


# High-volume / major US metro & healthcare/academic cities to prioritize first
TOP_US_CITIES_BY_STATE: Dict[str, List[str]] = {
    "AL": ["Birmingham", "Huntsville", "Mobile", "Montgomery"],
    "AK": ["Anchorage", "Fairbanks", "Juneau"],
    "AZ": ["Phoenix", "Tucson", "Scottsdale", "Mesa", "Tempe"],
    "AR": ["Little Rock", "Fayetteville", "Springdale", "Jonesboro"],
    "CA": [
        "Los Angeles", "San Francisco", "San Diego", "San Jose", "Sacramento",
        "Palo Alto", "Stanford", "La Jolla", "Irvine", "Oakland", "Fresno", "Long Beach"
    ],
    "CO": ["Denver", "Aurora", "Colorado Springs", "Boulder", "Anschutz"],
    "CT": ["New Haven", "Hartford", "Stamford", "Bridgeport", "Farmington"],
    "DE": ["Wilmington", "Newark", "Dover"],
    "DC": ["Washington"],
    "FL": [
        "Miami", "Orlando", "Tampa", "Jacksonville",
        "Rochester", "Coral Gables", "Fort Lauderdale", "Gainesville"
    ],
    "GA": ["Atlanta", "Augusta", "Savannah", "Macon", "Columbus"],
    "HI": ["Honolulu", "Hilo", "Kailua"],
    "ID": ["Boise", "Idaho Falls", "Coeur d'Alene"],
    "IL": [
        "Chicago", "Evanston", "Maywood", "Aurora", "Peoria",
        "Springfield", "Rockford", "Oak Brook"
    ],
    "IN": ["Indianapolis", "Fort Wayne", "Bloomington", "South Bend", "Evansville"],
    "IA": ["Iowa City", "Des Moines", "Cedar Rapids", "Davenport"],
    "KS": ["Kansas City", "Wichita", "Topeka", "Lawrence"],
    "KY": ["Louisville", "Lexington", "Bowling Green", "Covington"],
    "LA": ["New Orleans", "Baton Rouge", "Shreveport", "Lafayette"],
    "ME": ["Portland", "Bangor", "Lewiston"],
    "MD": ["Baltimore", "Bethesda", "Silver Spring", "Rockville"],
    "MA": [
        "Boston", "Cambridge", "Worcester", "Springfield", "Brookline",
        "Burlington", "Chestnut Hill", "Hyannis"
    ],
    "MI": ["Detroit", "Ann Arbor", "Grand Rapids", "Royal Oak", "Lansing"],
    "MN": ["Rochester", "Minneapolis", "Saint Paul", "Duluth"],
    "MS": ["Jackson", "Biloxi", "Hattiesburg", "Tupelo"],
    "MO": ["Saint Louis", "Kansas City", "Columbia", "Springfield"],
    "MT": ["Billings", "Missoula", "Bozeman", "Great Falls"],
    "NE": ["Omaha", "Lincoln", "Grand Island"],
    "NV": ["Las Vegas", "Reno", "Henderson"],
    "NH": ["Lebanon", "Manchester", "Nashua", "Concord"],
    "NJ": ["Newark", "New Brunswick", "Morristown", "Jersey City", "Princeton"],
    "NM": ["Albuquerque", "Santa Fe", "Las Cruces"],
    "NY": [
        "New York", "Brooklyn", "Bronx", "Manhasset", "Rochester",
        "Syracuse", "Buffalo", "Valhalla", "Stony Brook", "White Plains"
    ],
    "NC": [
        "Durham", "Chapel Hill", "Winston-Salem", "Charlotte", "Raleigh", "Greenville"
    ],
    "ND": ["Fargo", "Bismarck", "Grand Forks"],
    "OH": [
        "Cleveland", "Columbus", "Cincinnati", "Toledo", "Dayton", "Akron"
    ],
    "OK": ["Oklahoma City", "Tulsa", "Norman"],
    "OR": ["Portland", "Eugene", "Salem", "Bend"],
    "PA": [
        "Philadelphia", "Pittsburgh", "Hershey", "Danville", "Allentown", "Scranton"
    ],
    "RI": ["Providence", "Pawtucket", "Warwick"],
    "SC": ["Charleston", "Greenville", "Columbia", "Spartanburg"],
    "SD": ["Sioux Falls", "Rapid City"],
    "TN": ["Nashville", "Memphis", "Knoxville", "Chattanooga"],
    "TX": [
        "Houston", "Dallas", "Austin", "San Antonio", "Fort Worth",
        "Galveston", "Temple", "El Paso", "Lubbock"
    ],
    "UT": ["Salt Lake City", "Provo", "Ogden", "Murray"],
    "VT": ["Burlington", "South Burlington"],
    "VA": ["Charlottesville", "Richmond", "Norfolk", "Roanoke", "Falls Church"],
    "WA": ["Seattle", "Spokane", "Tacoma", "Bellevue"],
    "WV": ["Morgantown", "Charleston", "Huntington"],
    "WI": ["Madison", "Milwaukee", "Marshfield", "Green Bay"],
    "WY": ["Cheyenne", "Casper", "Laramie"],
}


def normalize_city_name(city: str) -> str:
    return re.sub(r"\s+", " ", (city or "").strip())


def build_us_city_queue(
    states: Iterable[str],
    extra_cities_by_state: Optional[Dict[str, List[str]]] = None,
    queries: Optional[List[str]] = None,
    job_functions: Optional[List[Tuple[str, str]]] = None,
    include_state_wide_fallback: bool = True,
) -> deque:
    """Build a prioritized queue of city-level search tasks for US states."""
    extra_cities_by_state = extra_cities_by_state or {}
    queries = queries if queries is not None else [""]
    job_functions = job_functions or []

    queue: deque = deque()
    seen_keys = set()

    for st in states:
        st_code = st.strip().upper()
        cities: List[str] = []
        for c in TOP_US_CITIES_BY_STATE.get(st_code, []) + extra_cities_by_state.get(st_code, []):
            cn = normalize_city_name(c)
            if cn and cn.lower() not in {x.lower() for x in cities}:
                cities.append(cn)

        if cities:
            for city in cities:
                for q in queries:
                    key = f"USA|ST={st_code}|CITY={city.lower()}|JOB=|Q={q.lower()}|D=0"
                    if key not in seen_keys:
                        seen_keys.add(key)
                        queue.append({
                            "country": "USA",
                            "state": st_code,
                            "city": city,
                            "job_code": "",
                            "job_label": "",
                            "query": q,
                            "depth": 0,
                        })
        elif include_state_wide_fallback:
            for q in queries:
                key = f"USA|ST={st_code}|CITY=|JOB=|Q={q.lower()}|D=0"
                if key not in seen_keys:
                    seen_keys.add(key)
                    queue.append({
                        "country": "USA",
                        "state": st_code,
                        "city": "",
                        "job_code": "",
                        "job_label": "",
                        "query": q,
                        "depth": 0,
                    })

    return queue


def split_capped_task(
    task: dict,
    job_functions: Optional[List[Tuple[str, str]]] = None,
    sub_queries: Optional[List[str]] = None,
    max_depth: int = 2,
) -> List[dict]:
    """Split a search task into narrower sub-slices when it hits the ~300-record cap or page limit."""
    depth = int(task.get("depth", 0))
    if depth >= max_depth:
        return []

    sub_tasks: List[dict] = []
    job_functions = job_functions or []
    sub_queries = sub_queries or []

    if not task.get("job_code") and job_functions:
        for job_code, job_label in job_functions:
            child = dict(task)
            child["job_code"] = job_code
            child["job_label"] = job_label
            child["depth"] = depth + 1
            sub_tasks.append(child)
        return sub_tasks

    if sub_queries and not task.get("query"):
        for sq in sub_queries:
            child = dict(task)
            child["query"] = sq
            child["depth"] = depth + 1
            sub_tasks.append(child)
        return sub_tasks

    if not task.get("_alpha_split"):
        for ch in "ABCDEFGHIJKLMNOPQRSTUVWXYZ":
            child = dict(task)
            base_q = (task.get("query") or "").strip()
            child["query"] = f"{base_q} {ch}".strip() if base_q else ch
            child["depth"] = depth + 1
            child["_alpha_split"] = True
            sub_tasks.append(child)
        return sub_tasks

    return []


class RateLimitPacer:
    """Gentle pacing + exponential backoff to stay under directory rate limits."""

    def __init__(self, base_delay: float = 1.5, jitter: float = 0.6, max_backoff: float = 60.0):
        self.base_delay = base_delay
        self.jitter = jitter
        self.max_backoff = max_backoff
        self.consecutive_throttles = 0

    def wait_between_searches(self) -> None:
        extra = (self.consecutive_throttles * 2.0) + (self.jitter * 0.5)
        time.sleep(min(self.base_delay + extra, self.max_backoff))

    def record_throttle(self) -> None:
        self.consecutive_throttles += 1
        sleep_for = min(self.base_delay * (2 ** self.consecutive_throttles), self.max_backoff)
        print(f"  [RateLimit] Backing off for {sleep_for:.1f}s (streak={self.consecutive_throttles})")
        time.sleep(sleep_for)

    def record_success(self) -> None:
        self.consecutive_throttles = 0


def run_city_queue_with_cap_handling(
    initial_queue: deque,
    completed_keys: set,
    execute_search_fn: Callable[[dict], Tuple[dict, int, bool]],
    on_results_fn: Callable[[dict, dict], None],
    on_task_done_fn: Callable[[str], None],
    job_functions: Optional[List[Tuple[str, str]]] = None,
    sub_queries: Optional[List[str]] = None,
    cap_threshold: int = 300,
    max_pages_per_search: int = 250,
    pacer: Optional[RateLimitPacer] = None,
) -> dict:
    """
    Execute tasks from the queue and split only when a search explicitly hits
    the ~300-record cap, reaches cap_threshold, or hits max_pages_per_search.
    """
    pacer = pacer or RateLimitPacer()
    stats = {
        "tasks_executed": 0,
        "tasks_split": 0,
        "tasks_dropped_at_max_depth": 0,
        "total_links_seen": 0,
    }

    while initial_queue:
        task = initial_queue.popleft()
        key = (
            f"USA|ST={task.get('state','')}|CITY={task.get('city','')}|"
            f"JOB={task.get('job_code','')}|Q={task.get('query','')}|D={task.get('depth',0)}"
        )
        if key in completed_keys:
            continue

        pacer.wait_between_searches()
        stats["tasks_executed"] += 1

        try:
            results, pages_visited, hit_cap_flag = execute_search_fn(task)
            pacer.record_success()
        except Exception as exc:
            msg = str(exc).lower()
            print(f"  [Task Error] City={task.get('city')} State={task.get('state')} Job={task.get('job_code')} -> {exc}")
            if any(tok in msg for tok in ("429", "rate limit", "too many requests", "server error", "503", "502")):
                pacer.record_throttle()
            else:
                # Short pause on navigation/selector timeouts so we don't stall for minutes
                time.sleep(min(pacer.base_delay, 2.0))
            if int(task.get("depth", 0)) < 1:
                retry_task = dict(task)
                retry_task["depth"] = int(task.get("depth", 0)) + 1
                initial_queue.append(retry_task)
            continue

        clean_results = {k: v for k, v in (results or {}).items() if isinstance(k, str) and k.startswith("http")}
        result_count = len(clean_results)
        stats["total_links_seen"] += result_count

        hit_cap_or_empty = bool(hit_cap_flag) or (result_count >= cap_threshold) or (pages_visited >= max_pages_per_search)

        if hit_cap_or_empty:
            children = split_capped_task(task, job_functions=job_functions, sub_queries=sub_queries)
            if children:
                stats["tasks_split"] += 1
                print(
                    f"  [Cap Split] State={task.get('state')} City={task.get('city')} "
                    f"Job={task.get('job_code')} Q={task.get('query')} (got {result_count}) -> "
                    f"queued {len(children)} narrower slices"
                )
                for child in reversed(children):
                    initial_queue.appendleft(child)
                continue
            else:
                stats["tasks_dropped_at_max_depth"] += 1

        if result_count > 0:
            on_results_fn(task, clean_results)

        completed_keys.add(key)
        on_task_done_fn(key)

    return stats


if __name__ == "__main__":
    q = build_us_city_queue(["CA", "NY"], queries=[""])
    print("Initial city queue size for CA & NY (blank query):", len(q))
    sample_task = q.popleft()
    splits = split_capped_task(sample_task, job_functions=[("R", "Radiologists"), ("PHYSIC", "Physicist")])
    print("Sample split count:", len(splits), "First split:", splits[0])