import csv
import re
import threading
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Dict, List

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from .rules import parse_scan_code


ARCHIVE_CSV_HEADER = ["DateTime", "ScanCode", "Polarity", "Process", "LargeLot", "Occurrence", "Status"]
SCANS_CSV_HEADER = ["ID", "DateTime", "ScanCode", "Polarity", "Process", "LargeLot", "Occurrence"]

# Excel column headers (legacy, kept for compatibility)
EXCEL_HEADERS = ["ID", "DateTime", "ScanCode", "Polarity", "Process", "LargeLot", "Occurrence"]


class ScanRepository:
    def __init__(self, db_path: str):
        self.db_path = db_path
        data_dir = Path(db_path).parent
        data_dir.mkdir(parents=True, exist_ok=True)
        
        # CSV storage path (replaces Excel for scans)
        self.scans_csv_path = str(data_dir / "scans.csv")
        self.archive_csv_path = str(data_dir / "scans_archive.csv")
        
        self._init_scans_csv()
        self._init_archive_csv()
        self._ensure_group_workbook()
        
        # in-memory cache for scans per (polarity, process)
        # key -> list[dict] sorted by id descending (most recent first)
        self._scans_cache: dict[tuple[str, str], List[dict]] = {}
        
        # Full scan cache - all scans loaded once, filtered on demand
        self._all_scans_cache: List[dict] | None = None
        self._all_scans_cache_lock = threading.Lock()
        
        # Cache for scan codes (code -> count) to avoid scanning CSV
        self._scan_code_count_cache: dict[str, int] | None = None
        
        # Cache for large lot counts: (large_lot.upper(), polarity, process) -> count
        self._large_lot_count_cache: dict[tuple[str, str, str], int] = {}
        
        # Cache for group value -> color mapping (code_value.upper() -> color_hex)
        self._group_value_color_cache: dict[str, str] | None = None
        
        # Cache for group colors: group_id -> color_hex (loaded once and reused)
        self._group_colors_cache: dict[int, str] | None = None
        # Cache for GroupMatches scan_id -> group_id mapping
        self._group_matches_cache: dict[int, int] | None = None

    def _init_scans_csv(self) -> None:
        """Create scans CSV with header if it doesn't exist yet."""
        path = Path(self.scans_csv_path)
        if not path.exists():
            with open(path, "w", newline="", encoding="utf-8") as csv_file:
                csv.writer(csv_file).writerow(SCANS_CSV_HEADER)

    def _ensure_group_workbook(self) -> None:
        """Create an empty Excel workbook for optional group features if missing."""
        db_path = Path(self.db_path)
        if db_path.exists():
            return

        workbook = Workbook()
        try:
            workbook.active.title = "Scans"
            workbook.create_sheet("Groups")
            workbook.create_sheet("GroupValues")
            workbook.create_sheet("GroupMatches")
            workbook.save(db_path)
        finally:
            workbook.close()
    
    def _load_all_scans_from_csv(self) -> List[dict]:
        """Load all scans from CSV into memory (cached)."""
        csv_path = Path(self.scans_csv_path)
        if not csv_path.exists():
            return []
        
        scans = []
        try:
            with open(csv_path, "r", newline="", encoding="utf-8") as csv_file:
                reader = csv.DictReader(csv_file)
                for row in reader:
                    try:
                        scans.append({
                            "id": int(row["ID"]),
                            "scanned_at": row["DateTime"],
                            "scan_code": row["ScanCode"],
                            "polarity": row["Polarity"],
                            "process": row["Process"],
                            "large_lot": row["LargeLot"],
                            "occurrence": int(row["Occurrence"]),
                        })
                    except (ValueError, KeyError):
                        continue
        except Exception:
            pass
        
        return scans
    
    def _rebuild_all_scans_cache(self) -> List[dict]:
        """Rebuild the full scans cache from CSV."""
        with self._all_scans_cache_lock:
            scans = self._load_all_scans_from_csv()
            self._all_scans_cache = scans
            # Rebuild scan code count cache
            self._scan_code_count_cache = {}
            for scan in scans:
                code = scan["scan_code"].upper()
                self._scan_code_count_cache[code] = self._scan_code_count_cache.get(code, 0) + 1
            
            # Invalidate large_lot count cache (will be rebuilt on demand)
            self._large_lot_count_cache.clear()
            
            return scans
    
    def _rebuild_group_value_color_cache(self) -> None:
        """Rebuild the cache mapping group values to colors."""
        cache: dict[str, str] = {}
        wb = None
        try:
            wb = load_workbook(self.db_path, read_only=True)
            if "GroupValues" not in wb.sheetnames or "Groups" not in wb.sheetnames:
                self._group_value_color_cache = cache
                return
            
            gv_ws = wb["GroupValues"]
            groups_ws = wb["Groups"]
            today = date.today().isoformat()
            
            # Build mapping: code_value.upper() -> color_hex
            # Prefer first active group found
            for gv_row in gv_ws.iter_rows(min_row=2, values_only=True):
                if not gv_row or len(gv_row) < 3:
                    continue
                code_value = str(gv_row[2]).upper()
                group_id = gv_row[1]
                
                # Skip if already found
                if code_value in cache:
                    continue
                
                # Find group and check if active
                for g_row in groups_ws.iter_rows(min_row=2, values_only=True):
                    if g_row and len(g_row) >= 4 and g_row[0] == group_id and g_row[2] >= today:
                        cache[code_value] = g_row[3]
                        break
        finally:
            if wb is not None:
                wb.close()
        
        self._group_value_color_cache = cache

    def _init_archive_csv(self) -> None:
        """Create archive CSV with header if it doesn't exist yet."""
        path = Path(self.archive_csv_path)
        if not path.exists():
            with open(path, "w", newline="", encoding="utf-8") as csv_file:
                csv.writer(csv_file).writerow(ARCHIVE_CSV_HEADER)

    def _append_to_archive(self, rows: list, status: str) -> None:
        """Append a list of scan data to the archive CSV."""
        with open(self.archive_csv_path, "a", newline="", encoding="utf-8") as csv_file:
            writer = csv.writer(csv_file)
            for row in rows:
                writer.writerow([
                    row["DateTime"],
                    row["ScanCode"],
                    row["Polarity"],
                    row["Process"],
                    row["LargeLot"],
                    row["Occurrence"],
                    status,
                ])

    def _get_next_id(self, worksheet = None) -> int:
        """Get the next available ID.
        
        If worksheet is provided (for Excel Groups/GroupValues/GroupMatches),
        use that. Otherwise, read from scans CSV cache.
        """
        if worksheet is not None:
            # Used for Excel-based Group sheets
            max_id = 0
            for row in worksheet.iter_rows(min_row=2, values_only=True):
                if row[0] is not None:
                    try:
                        max_id = max(max_id, int(row[0]))
                    except (ValueError, TypeError):
                        pass
            return max_id + 1
        
        # Used for CSV-based scans
        if self._all_scans_cache is None:
            self._rebuild_all_scans_cache()
        
        max_id = 0
        if self._all_scans_cache:
            max_id = max(scan["id"] for scan in self._all_scans_cache)
        return max_id + 1

    def count_large_lot(self, large_lot: str, polarity: str | None = None, process: str | None = None) -> int:
        """Count how many times a large_lot appears in the CSV cache.

        If polarity or process are provided, only count scans that match those filters.
        Uses in-memory cache to avoid rebuilding large cache for every scan.
        """
        target = str(large_lot).strip().upper()
        cache_key = (target, polarity or "", process or "")
        
        # Quick path: return cached value if available
        if cache_key in self._large_lot_count_cache:
            return self._large_lot_count_cache[cache_key]
        
        # Load cache if needed (may be slow first time)
        if self._all_scans_cache is None:
            self._rebuild_all_scans_cache()
        
        count = 0
        for scan in self._all_scans_cache:
            if str(scan.get("large_lot", "")).strip().upper() != target:
                continue
            if polarity is not None and scan.get("polarity") != polarity:
                continue
            if process is not None and scan.get("process") != process:
                continue
            count += 1
        
        # Cache the result
        self._large_lot_count_cache[cache_key] = count
        return count

    def add_scan(self, raw_code: str, async_post: bool = True) -> Dict[str, str]:
        import time
        t_start = time.perf_counter()
        
        parsed = parse_scan_code(raw_code)
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        occurrence = self.count_large_lot(parsed.large_lot, parsed.polarity, parsed.process) + 1

        # Get next ID quickly from cache
        scan_id = self._get_next_id()

        # Write to CSV (fast append, no lock issues)
        row_data = [
            scan_id,
            now,
            parsed.scan_code,
            parsed.polarity,
            parsed.process,
            parsed.large_lot,
            occurrence,
        ]
        
        try:
            with open(self.scans_csv_path, "a", newline="", encoding="utf-8") as csv_file:
                csv.writer(csv_file).writerow(row_data)
        except Exception:
            pass
        
        # Prepare scan data to return immediately
        result = {
            "id": str(scan_id),
            "scanned_at": now,
            "scan_code": parsed.scan_code,
            "polarity": parsed.polarity,
            "process": parsed.process,
            "large_lot": parsed.large_lot,
            "occurrence": occurrence,
        }
        
        # Add to in-memory cache IMMEDIATELY (O(1) operation)
        if self._all_scans_cache is None:
            self._all_scans_cache = []
        
        # Prepend to front of cache (most recent first)
        self._all_scans_cache.insert(0, result)
        
        # Update code count cache
        code = parsed.scan_code.upper()
        self._scan_code_count_cache[code] = self._scan_code_count_cache.get(code, 0) + 1
        
        # Invalidate filter caches (they'll be rebuilt on demand)
        self._scans_cache.pop((parsed.polarity, parsed.process), None)
        self._large_lot_count_cache.clear()

        def _post_process():
            try:
                # Rebuild cache from CSV to catch any other changes (slower, async)
                self._rebuild_all_scans_cache()
            except Exception:
                pass
            try:
                # Register group matches (may be expensive)
                self._register_scan_matches(scan_id, parsed.scan_code, parsed.large_lot, now)
            except Exception:
                pass
            try:
                # Cleanup old records if exceeded threshold
                self._cleanup_old_scans(parsed.polarity, parsed.process)
            except Exception:
                pass
        
        # Run all post-processing async in background
        if async_post:
            try:
                t = threading.Thread(target=_post_process, daemon=True)
                t.start()
            except Exception:
                # fallback to synchronous post processing
                _post_process()
        else:
            _post_process()

        elapsed_ms = (time.perf_counter() - t_start) * 1000
        print(f"[DEBUG] add_scan() total took {elapsed_ms:.1f}ms")
        
        return result

    def get_scans(self, polarity: str, process: str, limit: int = 1000) -> List[dict]:
        """Get scans filtered by polarity and process, ordered by ID descending.

        This method uses an in-memory cache loaded from CSV.
        """
        key = (polarity, process)
        cached = self._scans_cache.get(key)
        if cached is None:
            # Load all scans into memory if not already done
            if self._all_scans_cache is None:
                self._rebuild_all_scans_cache()
            
            # Filter by polarity and process
            results = [
                scan for scan in self._all_scans_cache
                if scan.get("polarity") == polarity and scan.get("process") == process
            ]
            
            # Sort by ID descending (most recent first)
            results.sort(key=lambda x: x["id"], reverse=True)
            self._scans_cache[key] = results
            cached = results

        if limit is None:
            return list(cached)

        return cached[:limit]

    def get_large_lots(self, polarity: str, process: str, limit: int | None = None) -> set[str]:
        """Return a set of Large Lot values for given polarity+process.

        If `limit` is provided, only the most recent `limit` scans for that
        polarity+process are considered (faster). If `limit` is None the whole
        dataset is scanned.
        """
        if limit is not None:
            # Reuse get_scans which already returns latest rows ordered by ID desc
            rows = self.get_scans(polarity, process, limit=limit)
            lots: set[str] = set()
            for r in rows:
                if r.get("large_lot"):
                    lots.add(str(r.get("large_lot")).strip().upper())
            return lots

        # Scan all data
        if self._all_scans_cache is None:
            self._rebuild_all_scans_cache()
        
        lots: set[str] = set()
        for scan in self._all_scans_cache:
            if scan.get("polarity") == polarity and scan.get("process") == process and scan.get("large_lot"):
                lots.add(str(scan.get("large_lot")).strip().upper())
        return lots

    def has_large_lot(self, large_lot: str, polarity: str, process: str, limit: int | None = None) -> bool:
        """Return True if `large_lot` appears within the most recent `limit` scans
        for the given polarity+process. If `limit` is None, search the whole
        cache. The search stops as soon as a match is found.
        """
        if not large_lot:
            return False

        target = str(large_lot).strip().upper()

        if limit is not None:
            # Quick path: only load if cache is already loaded (don't load for validation!)
            if self._all_scans_cache is None:
                # Don't wait for full cache load - just check memory caches or return False
                return False
            
            # Load filter cache if needed
            key = (polarity, process)
            cached = self._scans_cache.get(key)
            if cached is None:
                # Filter and cache
                results = [
                    scan for scan in self._all_scans_cache
                    if scan.get("polarity") == polarity and scan.get("process") == process
                ]
                results.sort(key=lambda x: x["id"], reverse=True)
                self._scans_cache[key] = results
                cached = results
            
            # Search in cached results
            for i, r in enumerate(cached):
                if i >= limit:
                    break
                try:
                    ll = str(r.get("large_lot", "")).strip().upper()
                except Exception:
                    ll = ""
                if ll and ll == target:
                    return True
            return False

        # Search all data (only if cache already loaded)
        if self._all_scans_cache is None:
            return False
        
        for scan in self._all_scans_cache:
            if scan.get("polarity") == polarity and scan.get("process") == process:
                try:
                    ll = str(scan.get("large_lot", "")).strip().upper()
                except Exception:
                    ll = ""
                if ll == target:
                    return True
        return False

    @staticmethod
    def _validate_group_values(values: List[str]) -> List[str]:
        normalized = []
        seen = set()
        for raw_value in values:
            value = str(raw_value).strip().upper()
            if not value:
                continue
            if not re.fullmatch(r"[A-Z0-9]{6,10}", value):
                raise ValueError(f"Nieprawidłowa wartość grupy: {value}")
            if value in seen:
                continue
            seen.add(value)
            normalized.append(value)

        if not normalized:
            raise ValueError("Grupa musi zawierać przynajmniej jedną wartość.")
        return normalized

    @staticmethod
    def _validate_group_expiry(expires_at: str) -> str:
        try:
            expiry_date = date.fromisoformat(expires_at)
        except ValueError as error:
            raise ValueError("Data ważności musi mieć format RRRR-MM-DD.") from error

        today = date.today()
        max_day = today + timedelta(days=30)
        if expiry_date < today:
            raise ValueError("Data ważności nie może być z przeszłości.")
        if expiry_date > max_day:
            raise ValueError("Data ważności może być maksymalnie 30 dni do przodu.")
        return expiry_date.isoformat()

    @staticmethod
    def _validate_group_color(color_hex: str) -> str:
        color = str(color_hex).strip().upper()
        if not re.fullmatch(r"#[0-9A-F]{6}", color):
            raise ValueError("Kolor grupy musi być w formacie #RRGGBB.")
        return color

    def create_group(self, name: str, expires_at: str, color_hex: str, values: List[str], comment: str = "") -> int:
        group_name = str(name).strip()
        if not group_name:
            raise ValueError("Nazwa grupy jest wymagana.")

        normalized_expiry = self._validate_group_expiry(expires_at)
        normalized_color = self._validate_group_color(color_hex)
        normalized_values = self._validate_group_values(values)
        created_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        # For Excel, we'll use a separate sheet for groups
        wb = None
        try:
            wb = load_workbook(self.db_path)
            
            # Create groups sheet if it doesn't exist
            if "Groups" not in wb.sheetnames:
                groups_ws = wb.create_sheet("Groups")
                groups_ws.append(["ID", "Name", "ExpiresAt", "ColorHex", "Comment", "CreatedAt"])
                groups_ws.column_dimensions['A'].width = 8
                groups_ws.column_dimensions['B'].width = 25
                groups_ws.column_dimensions['C'].width = 15
                groups_ws.column_dimensions['D'].width = 12
                groups_ws.column_dimensions['E'].width = 30
                groups_ws.column_dimensions['F'].width = 20
            
            # Create group_values sheet if it doesn't exist
            if "GroupValues" not in wb.sheetnames:
                gv_ws = wb.create_sheet("GroupValues")
                gv_ws.append(["ID", "GroupID", "Value"])
                gv_ws.column_dimensions['A'].width = 8
                gv_ws.column_dimensions['B'].width = 12
                gv_ws.column_dimensions['C'].width = 15
            
            # Create group_matches sheet if it doesn't exist
            if "GroupMatches" not in wb.sheetnames:
                gm_ws = wb.create_sheet("GroupMatches")
                gm_ws.append(["ID", "GroupID", "ScanID", "MatchedAt"])
                gm_ws.column_dimensions['A'].width = 8
                gm_ws.column_dimensions['B'].width = 12
                gm_ws.column_dimensions['C'].width = 12
                gm_ws.column_dimensions['D'].width = 20
            
            groups_ws = wb["Groups"]
            gv_ws = wb["GroupValues"]
            
            # Get next group ID
            group_id = self._get_next_id(groups_ws)
            
            # Add group
            groups_ws.append([group_id, group_name, normalized_expiry, normalized_color, comment, created_at])
            
            # Add values
            for value in normalized_values:
                gv_ws.append([self._get_next_id(gv_ws), group_id, value])
            
            wb.save(self.db_path)
        finally:
            if wb is not None:
                wb.close()
        
        self._rebuild_group_matches(group_id)
        self._invalidate_group_cache()
        
        return group_id

    def update_group(self, group_id: int, name: str, expires_at: str, color_hex: str, values: List[str], comment: str = "") -> None:
        group_name = str(name).strip()
        if not group_name:
            raise ValueError("Nazwa grupy jest wymagana.")

        normalized_expiry = self._validate_group_expiry(expires_at)
        normalized_color = self._validate_group_color(color_hex)
        normalized_values = self._validate_group_values(values)

        wb = None
        try:
            wb = load_workbook(self.db_path)
            groups_ws = wb["Groups"]
            gv_ws = wb["GroupValues"]
            
            # Update group
            for row in groups_ws.iter_rows(min_row=2):
                if row[0].value == group_id:
                    row[1].value = group_name
                    row[2].value = normalized_expiry
                    row[3].value = normalized_color
                    row[4].value = comment
                    break
            
            # Delete old values
            rows_to_delete = []
            for row in gv_ws.iter_rows(min_row=2):
                if row[1].value == group_id:
                    rows_to_delete.append(row[0].row)
            
            for row_num in reversed(rows_to_delete):
                gv_ws.delete_rows(row_num)
            
            # Add new values
            for value in normalized_values:
                gv_ws.append([self._get_next_id(gv_ws), group_id, value])
            
            wb.save(self.db_path)
        finally:
            if wb is not None:
                wb.close()
        
        self._rebuild_group_matches(group_id)
        self._invalidate_group_cache()

    def delete_group(self, group_id: int) -> None:
        wb = None
        try:
            wb = load_workbook(self.db_path)
            groups_ws = wb["Groups"]
            gv_ws = wb["GroupValues"]
            gm_ws = wb["GroupMatches"]
            
            # Delete group
            for row in groups_ws.iter_rows(min_row=2):
                if row[0].value == group_id:
                    groups_ws.delete_rows(row[0].row)
                    break
            
            # Delete values
            rows_to_delete = []
            for row in gv_ws.iter_rows(min_row=2):
                if row[1].value == group_id:
                    rows_to_delete.append(row[0].row)
            
            for row_num in reversed(rows_to_delete):
                gv_ws.delete_rows(row_num)
            
            # Delete matches
            rows_to_delete = []
            for row in gm_ws.iter_rows(min_row=2):
                if row[1].value == group_id:
                    rows_to_delete.append(row[0].row)
            
            for row_num in reversed(rows_to_delete):
                gm_ws.delete_rows(row_num)
            
            wb.save(self.db_path)
        finally:
            if wb is not None:
                wb.close()
        
        self._invalidate_group_cache()

    def get_groups(self) -> List[dict]:
        excel_path = Path(self.db_path)
        if not excel_path.exists():
            return []
        
        wb = None
        try:
            wb = load_workbook(self.db_path, read_only=True)
            if "Groups" not in wb.sheetnames or "GroupValues" not in wb.sheetnames or "GroupMatches" not in wb.sheetnames:
                return []
            
            groups_ws = wb["Groups"]
            gv_ws = wb["GroupValues"]
            gm_ws = wb["GroupMatches"]
            
            today = date.today().isoformat()
            groups = []
            
            for row in groups_ws.iter_rows(min_row=2, values_only=True):
                if len(row) < 6:
                    continue
                
                group_id = row[0]
                is_active = 1 if row[2] >= today else 0
                
                # Count values
                values_count = sum(1 for r in gv_ws.iter_rows(min_row=2, values_only=True) if r[1] == group_id)
                
                # Count matches
                matches_count = sum(1 for r in gm_ws.iter_rows(min_row=2, values_only=True) if r[1] == group_id)
                
                groups.append({
                    "id": group_id,
                    "name": row[1],
                    "expires_at": row[2],
                    "color_hex": row[3],
                    "created_at": row[5],
                    "is_active": is_active,
                    "values_count": values_count,
                    "matches_count": matches_count,
                })
        finally:
            if wb is not None:
                wb.close()
        
        return groups

    def get_group(self, group_id: int) -> dict | None:
        wb = None
        try:
            wb = load_workbook(self.db_path, read_only=True)
            groups_ws = wb["Groups"]
            
            for row in groups_ws.iter_rows(min_row=2, values_only=True):
                if row[0] == group_id:
                    return {
                        "id": row[0],
                        "name": row[1],
                        "expires_at": row[2],
                        "color_hex": row[3],
                        "comment": row[4],
                        "created_at": row[5],
                    }
        finally:
            if wb is not None:
                wb.close()
        
        return None

    def get_group_values(self, group_id: int) -> List[str]:
        wb = None
        try:
            wb = load_workbook(self.db_path, read_only=True)
            gv_ws = wb["GroupValues"]
            
            values = []
            for row in gv_ws.iter_rows(min_row=2, values_only=True):
                if row[1] == group_id:
                    values.append(str(row[2]))
        finally:
            if wb is not None:
                wb.close()
        
        return values

    def get_scan_group_colors(self, scan_ids: List[int]) -> Dict[int, str]:
        if not scan_ids:
            return {}

        # Load cache if not already loaded
        if self._group_colors_cache is None or self._group_matches_cache is None:
            self._load_group_caches()
        
        # Build result from cached data
        group_colors = self._group_colors_cache or {}
        group_matches = self._group_matches_cache or {}
        
        color_map = {}
        scan_ids_set = set(scan_ids)
        for scan_id, group_id in group_matches.items():
            if scan_id in scan_ids_set and group_id in group_colors:
                color_map[scan_id] = group_colors[group_id]
        
        return color_map

    def _load_group_caches(self) -> None:
        """Load and cache group colors and matches from Excel."""
        self._group_colors_cache = {}
        self._group_matches_cache = {}
        
        wb = None
        try:
            wb = load_workbook(self.db_path, read_only=True)
            if "GroupMatches" not in wb.sheetnames or "Groups" not in wb.sheetnames:
                return

            gm_ws = wb["GroupMatches"]
            groups_ws = wb["Groups"]
            
            # Load group_id -> color_hex map
            for row in groups_ws.iter_rows(min_row=2, values_only=True):
                if row[0] is not None and row[3] is not None:
                    self._group_colors_cache[row[0]] = row[3]
            
            # Load scan_id -> group_id matches
            for row in gm_ws.iter_rows(min_row=2, values_only=True):
                scan_id = row[2]
                group_id = row[1]
                if scan_id is not None and group_id is not None:
                    self._group_matches_cache[scan_id] = group_id
        finally:
            if wb is not None:
                wb.close()

    def _invalidate_group_cache(self) -> None:
        """Invalidate cached group data (call after modifying groups or matches)."""
        self._group_colors_cache = None
        self._group_matches_cache = None
        self._group_value_color_cache = None

    def get_scan_group_infos(self, scan_ids: List[int]) -> Dict[int, Dict[str, str]]:
        """Return a mapping scan_id -> group info dict."""
        if not scan_ids:
            return {}

        wb = None
        try:
            wb = load_workbook(self.db_path, read_only=True)
            if "GroupMatches" not in wb.sheetnames or "Groups" not in wb.sheetnames:
                return {}

            gm_ws = wb["GroupMatches"]
            groups_ws = wb["Groups"]
            
            today = date.today().isoformat()
            
            # Build group_id -> info map (only active groups)
            group_info_map = {}
            for row in groups_ws.iter_rows(min_row=2, values_only=True):
                if row[2] >= today:  # Active group
                    group_info_map[row[0]] = {
                        "group_id": row[0],
                        "group_name": row[1],
                        "color_hex": row[3],
                        "comment": row[4],
                    }
            
            # Find matches
            info_map = {}
            for row in gm_ws.iter_rows(min_row=2, values_only=True):
                scan_id = row[2]
                if scan_id in scan_ids and scan_id not in info_map:
                    group_id = row[1]
                    if group_id in group_info_map:
                        info_map[scan_id] = group_info_map[group_id]
        finally:
            if wb is not None:
                wb.close()
        
        return info_map

    def get_group_info_by_value(self, code_value: str) -> Dict[str, str] | None:
        """Return group info for a matching active group by value."""
        wb = None
        try:
            wb = load_workbook(self.db_path, read_only=True)
            if "GroupValues" not in wb.sheetnames or "Groups" not in wb.sheetnames:
                return None

            gv_ws = wb["GroupValues"]
            groups_ws = wb["Groups"]
            
            today = date.today().isoformat()
            
            # Find matching value in active group
            for gv_row in gv_ws.iter_rows(min_row=2, values_only=True):
                if gv_row[2].upper() == code_value.upper():
                    group_id = gv_row[1]
                    # Check if group is active
                    for g_row in groups_ws.iter_rows(min_row=2, values_only=True):
                        if g_row[0] == group_id and g_row[2] >= today:
                            return {
                                "group_id": g_row[0],
                                "group_name": g_row[1],
                                "color_hex": g_row[3],
                                "comment": g_row[4],
                            }
        finally:
            if wb is not None:
                wb.close()
        
        return None

    def get_group_color_by_value(self, code_value: str) -> str | None:
        """Return the color_hex of the first active group that matches the given value (cached lookup O(1))."""
        if self._group_value_color_cache is None:
            self._rebuild_group_value_color_cache()
        
        return self._group_value_color_cache.get(code_value.upper())

    def count_scan_code_occurrences(self, scan_code: str) -> int:
        """Return how many times scan_code appears in the scans cache (O(1) lookup)."""
        if self._scan_code_count_cache is None:
            self._rebuild_all_scans_cache()
        
        code = scan_code.upper()
        return self._scan_code_count_cache.get(code, 0)

    def _register_scan_matches(self, scan_id: int, scan_code: str, large_lot: str, matched_at: str) -> None:
        """Register matches between a scan and active groups."""
        wb = None
        try:
            wb = load_workbook(self.db_path)
            if "GroupValues" not in wb.sheetnames or "Groups" not in wb.sheetnames or "GroupMatches" not in wb.sheetnames:
                return
            
            gv_ws = wb["GroupValues"]
            groups_ws = wb["Groups"]
            gm_ws = wb["GroupMatches"]
            
            today = date.today().isoformat()
            
            # Find matching group values
            matching_group_ids = set()
            for gv_row in gv_ws.iter_rows(min_row=2, values_only=True):
                if gv_row[2].upper() in [scan_code.upper(), large_lot.upper()]:
                    # Check if group is active
                    for g_row in groups_ws.iter_rows(min_row=2, values_only=True):
                        if g_row[0] == gv_row[1] and g_row[2] >= today:
                            matching_group_ids.add(gv_row[1])
            
            # Add matches (avoid duplicates)
            existing_matches = set()
            max_gm_id = 0
            for gm_row in gm_ws.iter_rows(min_row=2, values_only=True):
                existing_matches.add((gm_row[1], gm_row[2]))
                if gm_row[0] is not None:
                    try:
                        max_gm_id = max(max_gm_id, int(gm_row[0]))
                    except (ValueError, TypeError):
                        pass
            
            for group_id in matching_group_ids:
                if (group_id, scan_id) not in existing_matches:
                    max_gm_id += 1
                    gm_ws.append([max_gm_id, group_id, scan_id, matched_at])
            
            wb.save(self.db_path)
        finally:
            if wb is not None:
                wb.close()
        
        # NOTE: Not invalidating group cache here - new scans won't have colors until refresh
        # This avoids expensive file re-read every time a scan is added

    def _rebuild_group_matches(self, group_id: int) -> None:
        """Rebuild all matches for a specific group."""
        wb = None
        try:
            wb = load_workbook(self.db_path)
            if "Groups" not in wb.sheetnames or "GroupValues" not in wb.sheetnames or "GroupMatches" not in wb.sheetnames:
                return
            
            groups_ws = wb["Groups"]
            gv_ws = wb["GroupValues"]
            gm_ws = wb["GroupMatches"]
            
            # Check if group is active
            group_row = None
            for row in groups_ws.iter_rows(min_row=2, values_only=True):
                if row[0] == group_id:
                    group_row = row
                    break
            
            if not group_row or group_row[2] < date.today().isoformat():
                return
            
            # Get group values
            values = []
            for row in gv_ws.iter_rows(min_row=2, values_only=True):
                if row[1] == group_id:
                    values.append(str(row[2]).upper())
            
            if not values:
                return
            
            # Delete old matches for this group
            rows_to_delete = []
            for row in gm_ws.iter_rows(min_row=2):
                if row[1].value == group_id:
                    rows_to_delete.append(row[0].row)
            
            for row_num in reversed(rows_to_delete):
                gm_ws.delete_rows(row_num)
            
            # Get ID for new matches
            max_gm_id = 0
            for row in gm_ws.iter_rows(min_row=2, values_only=True):
                if row[0] is not None:
                    try:
                        max_gm_id = max(max_gm_id, int(row[0]))
                    except (ValueError, TypeError):
                        pass
            
            # Find matching scans from cache and create matches
            if self._all_scans_cache is None:
                self._rebuild_all_scans_cache()
            
            for scan in self._all_scans_cache:
                scan_code = str(scan.get("scan_code", "")).upper()
                large_lot = str(scan.get("large_lot", "")).upper()
                
                if scan_code in values or large_lot in values:
                    max_gm_id += 1
                    gm_ws.append([max_gm_id, group_id, scan["id"], scan["scanned_at"]])
            
            wb.save(self.db_path)
        finally:
            if wb is not None:
                wb.close()
        
        self._invalidate_group_cache()

    def search_scans(self, query: str, limit: int = 300) -> List[dict]:
        """Search scans by query string."""
        normalized_query = query.strip().upper()
        if not normalized_query:
            return []

        if self._all_scans_cache is None:
            self._rebuild_all_scans_cache()
        
        results = []
        for scan in self._all_scans_cache:
            scan_code = str(scan.get("scan_code", "")).upper()
            large_lot = str(scan.get("large_lot", "")).upper()
            
            if normalized_query in scan_code or normalized_query in large_lot:
                # Determine match field
                if normalized_query in scan_code and normalized_query in large_lot:
                    match_field = "LOT ID + Large Lot"
                elif normalized_query in scan_code:
                    match_field = "LOT ID"
                else:
                    match_field = "Large Lot"
                
                results.append({
                    "id": scan["id"],
                    "scanned_at": scan["scanned_at"],
                    "scan_code": scan["scan_code"],
                    "large_lot": scan["large_lot"],
                    "occurrence": scan["occurrence"],
                    "polarity": scan["polarity"],
                    "process": scan["process"],
                    "match_field": match_field,
                })
        
        # Sort by ID descending and limit
        results.sort(key=lambda x: x["id"], reverse=True)
        return results[:limit]

    def delete_scan(self, scan_id: int) -> None:
        """Delete a scan by ID and archive it."""
        row_to_delete = None
        
        if self._all_scans_cache is None:
            self._rebuild_all_scans_cache()
        
        # Find the scan to archive
        for scan in self._all_scans_cache:
            if scan["id"] == scan_id:
                row_to_delete = {
                    "DateTime": scan["scanned_at"],
                    "ScanCode": scan["scan_code"],
                    "Polarity": scan["polarity"],
                    "Process": scan["process"],
                    "LargeLot": scan["large_lot"],
                    "Occurrence": scan["occurrence"],
                }
                break
        
        if not row_to_delete:
            return
        
        # Read CSV, filter out the scan, rewrite
        try:
            all_scans = self._load_all_scans_from_csv()
            remaining = [s for s in all_scans if s["id"] != scan_id]
            
            with open(self.scans_csv_path, "w", newline="", encoding="utf-8") as csv_file:
                writer = csv.writer(csv_file)
                writer.writerow(SCANS_CSV_HEADER)
                for scan in remaining:
                    writer.writerow([
                        scan["id"],
                        scan["scanned_at"],
                        scan["scan_code"],
                        scan["polarity"],
                        scan["process"],
                        scan["large_lot"],
                        scan["occurrence"],
                    ])
            
            # Rebuild cache
            self._rebuild_all_scans_cache()
        except Exception:
            pass
        
        # Archive the deleted row
        if row_to_delete:
            self._append_to_archive([row_to_delete], "Deleted")
        
        self._invalidate_group_cache()

    def _cleanup_old_scans(self, polarity: str, process: str, max_records: int = 5000, delete_count: int = 500) -> None:
        """Archive and remove oldest records if polarity+process exceeds max_records."""
        if self._all_scans_cache is None:
            self._rebuild_all_scans_cache()
        
        # Count current records for this polarity+process
        matching_scans = [
            s for s in self._all_scans_cache
            if s.get("polarity") == polarity and s.get("process") == process
        ]
        
        total = len(matching_scans)
        
        if total <= max_records:
            return
        
        # Sort by ID (oldest first) and take the oldest delete_count
        matching_scans.sort(key=lambda x: x["id"])
        scans_to_delete = matching_scans[:delete_count]
        
        # Archive them
        archive_rows = []
        for scan in scans_to_delete:
            archive_rows.append({
                "DateTime": scan["scanned_at"],
                "ScanCode": scan["scan_code"],
                "Polarity": scan["polarity"],
                "Process": scan["process"],
                "LargeLot": scan["large_lot"],
                "Occurrence": scan["occurrence"],
            })
        
        if archive_rows:
            self._append_to_archive(archive_rows, "AutoDeleted")
        
        # Delete from CSV
        try:
            ids_to_delete = {s["id"] for s in scans_to_delete}
            all_scans = self._load_all_scans_from_csv()
            remaining = [s for s in all_scans if s["id"] not in ids_to_delete]
            
            with open(self.scans_csv_path, "w", newline="", encoding="utf-8") as csv_file:
                writer = csv.writer(csv_file)
                writer.writerow(SCANS_CSV_HEADER)
                for scan in remaining:
                    writer.writerow([
                        scan["id"],
                        scan["scanned_at"],
                        scan["scan_code"],
                        scan["polarity"],
                        scan["process"],
                        scan["large_lot"],
                        scan["occurrence"],
                    ])
            
            # Rebuild cache
            self._rebuild_all_scans_cache()
        except Exception:
            pass

    def clear_all_scans(self) -> None:
        """Clear all scans from the CSV file."""
        if self._all_scans_cache is None:
            self._rebuild_all_scans_cache()
        
        archive_rows = []
        for scan in self._all_scans_cache:
            archive_rows.append({
                "DateTime": scan["scanned_at"],
                "ScanCode": scan["scan_code"],
                "Polarity": scan["polarity"],
                "Process": scan["process"],
                "LargeLot": scan["large_lot"],
                "Occurrence": scan["occurrence"],
            })
        
        if archive_rows:
            self._append_to_archive(archive_rows, "Cleared")
        
        # Clear CSV (keep header only)
        try:
            with open(self.scans_csv_path, "w", newline="", encoding="utf-8") as csv_file:
                csv.writer(csv_file).writerow(SCANS_CSV_HEADER)
            
            # Rebuild cache (will be empty)
            self._rebuild_all_scans_cache()
        except Exception:
            pass

    def get_all_scans(self) -> List[dict]:
        """Get all scans from the CSV cache."""
        if self._all_scans_cache is None:
            self._rebuild_all_scans_cache()
        
        return list(self._all_scans_cache)

    def export_csv(self, file_path: str) -> None:
        """Export all scans to a CSV file."""
        if self._all_scans_cache is None:
            self._rebuild_all_scans_cache()
        
        with open(file_path, "w", newline="", encoding="utf-8") as csv_file:
            writer = csv.writer(csv_file)
            writer.writerow(["DateTime", "ScanCode", "Polarity", "Process", "LargeLot", "Occurrence"])
            for scan in self._all_scans_cache:
                writer.writerow([
                    scan["scanned_at"],
                    scan["scan_code"],
                    scan["polarity"],
                    scan["process"],
                    scan["large_lot"],
                    scan["occurrence"],
                ])
