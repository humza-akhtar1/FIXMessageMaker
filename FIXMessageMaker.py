import pandas as pd
import json
from datetime import datetime, timezone
from typing import Dict, List, Optional
import os
import random

# FIXMessageMaker (Creates FIX messages from Excel and JSON config)
class FIXMessageMaker:
	# Initialize the code with config file 
	def __init__(self, config_file: str = "fix_config.json"):
		self.config_file = config_file
		self.config = self.load_config()
		self.message_sequence = 1

	# Below function loads configuration from a EXCEL file	
	def load_config(self) -> Dict:

		#Whatever you want to set as default config values
		default_config = {
			"8": "FIX.4.2",
			"35": "D",
			"47": "P", 
			"8010": "Y",
			"18": "1",
			"40": "1",
			"59": "0",
		}
		if os.path.exists(self.config_file):
			try:
				with open(self.config_file, 'r') as f:
					loaded_config = json.load(f)
					# Filter out any non-FIX tag entries (like comments starting with _)
					fix_config = {k: v for k, v in loaded_config.items() 
								if not k.startswith('_')}
					return fix_config if fix_config else default_config
			except Exception as e:
				print(f"Error loading config file: {e}. Using default configuration.")
				return default_config
		else:
			# Creates default config file
			self.save_config(default_config)
			print(f"Created default config file: {self.config_file}")
			return default_config
	
	# Below function saves configuration to a JSON file
	def save_config(self, config: Dict):
		try:
			with open(self.config_file, 'w') as f:
				json.dump(config, f, indent=4)
			print(f"Configuration saved to {self.config_file}")
		except Exception as e:
			print(f"Error saving config: {e}")
	
	# Update specific configuration value (Args-> key = FIX TAG, value = FIX TAG VALUE)
	def update_config(self, key: str, value: str):

		self.config[key] = value
		self.save_config(self.config)
	
	# Below function reads Excel file and validates required columns
	def read_excel(self, file_path: str) -> pd.DataFrame:
		try:
			# Read Excel file - supports both .xlsx and .xls
			df = pd.read_excel(file_path)
			
			# Validate required columns
			required_columns = ['Symbol', 'Quantity']
			missing_columns = [col for col in required_columns if col not in df.columns]
			
			if missing_columns:
				# Try case-insensitive column matching
				df.columns = df.columns.str.strip()
				for col in df.columns:
					if col.lower() == 'symbol':
						df.rename(columns={col: 'Symbol'}, inplace=True)
					elif col.lower() in ['quantity', 'qty']:
						df.rename(columns={col: 'Quantity'}, inplace=True)
				
				# Re-check for missing columns
				missing_columns = [col for col in required_columns if col not in df.columns]
				if missing_columns:
					raise ValueError(f"Missing required columns: {missing_columns}")
			
			# Validate quantity values (should be 1 or 2)
			invalid_qty = df[~df['Quantity'].isin([1, 2])]
			if not invalid_qty.empty:
				print(f"Warning: Found quantities other than 1 or 2: {invalid_qty['Quantity'].unique()}")
			return df
		except Exception as e:
			raise Exception(f"Error reading Excel file: {e}")
	
	# Below function generates FIX message for a single equity order
	def generate_fix_message(self, symbol: str, quantity: int, MPID: str, Account: str,
						   price: Optional[float] = None, st_price: Optional[float] = None,
						   cl_ord_id: Optional[str] = None, client_id: Optional[str] = None,
						   exec_inst: Optional[str] = None, tag_9416: Optional[str] = None,
						   tag_9303: Optional[str] = None, tag_9479: Optional[str] = None,
						   tag_19479: Optional[str] = None, time_in_force: Optional[str] = None,
						   tag_8000: Optional[str] = None) -> str:
		# Generate timestamps
		sending_time = datetime.now(timezone.utc).strftime("%Y%m%d-%H:%M:%S.%f")[:-3]
		
		# Generate unique ClOrdID if not provided
		if not cl_ord_id:
			cl_ord_id = f"TEST{datetime.now(timezone.utc).strftime('%Y%m%d%H%M%S')}{self.message_sequence:06d}"
		
		# Generate unique ClientID (tag 109) if not provided
		if not client_id:
			client_id = f"TEST1{self.message_sequence:06d}"
		
		# Build FIX message dictionary
		fix_message = {
			# "8": self.config["8"],           # BeginString
			"9": "0",                         # BodyLength (placeholder, will be calculated)
			# "35": self.config["35"],          # MsgType (D = New Order Single)
			"34": str(self.message_sequence), # MsgSeqNum
			# "49": self.config["49"],          # SenderCompID
			"52": sending_time,               # SendingTime
			# "56": self.config["56"],          # TargetCompID
			"109": client_id,                 # ClientID
			"115": MPID,        # OnBehalfOfCompID
			"1": Account,            # Account
			"11": cl_ord_id,                  # ClOrdID
			"21": "1",                        # HandlInst (1 = Automated execution)
			"38": str(quantity),              # OrderQty
			"55": symbol,                     # Symbol
			"60": sending_time,               # TransactTime
		}
		# Add Excel-configurable tags
		if exec_inst is not None:
			fix_message["18"] = exec_inst    # ExecInst
		if time_in_force is not None:
			fix_message["59"] = time_in_force  # TimeInForce
		if tag_9416 is not None:
			fix_message["9416"] = tag_9416
		if tag_9303 is not None:
			fix_message["9303"] = tag_9303
		if tag_9479 is not None:
			fix_message["9479"] = tag_9479
		if tag_19479 is not None:
			fix_message["19479"] = tag_19479
		if tag_8000 is not None:
			fix_message["8000"] = tag_8000
		for i in self.config["TagValues"]:
			# Skip option-specific tags for equity orders
			if i not in ["201", "204"]:
				fix_message[i] = self.config["TagValues"][i]

		# Add price for limit orders (40=2) and stop-limit orders (40=4)
		if price is not None and self.config["TagValues"]["40"] in ["2", "4"]:
			fix_message["44"] = str(price)
			
        # Add stop_price for stop orders (40=3) and stop-limit orders (40=4)
		if st_price is not None and self.config["TagValues"]["40"] in ["3", "4"]:
			fix_message["99"] = str(st_price)
		
		# Build message body (excluding header fields 8 and 9)
		body_fields = {k: v for k, v in fix_message.items() if k not in ["8", "9", "10"]}
		body = self.build_fix_string(body_fields)
		
		# Calculate body length
		body_length = len(body)
		fix_message["9"] = str(body_length)
		
		# Calculate checksum
		full_message_for_checksum = self.build_fix_string({k: v for k, v in fix_message.items() if k != "10"})
		checksum = self.calculate_checksum(full_message_for_checksum)
		fix_message["10"] = checksum
		
		# Build final message
		final_message = self.build_fix_string(fix_message)
		
		# Increment sequence number
		self.message_sequence += 1
		return final_message
	
	# Below function builds FIX message string from field dictionary
	def build_fix_string(self, fields: Dict[str, str]) -> str:
		# FIX field order - Read from config if available, otherwise use default
		tag_order = self.config.get("TagOrder", None)
		
		if tag_order is None:
			# Fallback to default order if not in config
			tag_order = ["8", "9", "35", "34", "49", "52", "56", "57", "115", "1", "11", "38", "40", "21", "44", "99","54", "55", "59", "60", "18", "47",
						 "100", "167", "200","201","202","203","204","205","439", "440", "555","99921"]
		
		message_parts = []
		
		# Add fields in the correct order
		for tag in tag_order:
			if tag in fields:
				message_parts.append(f"{tag}={fields[tag]}")
		
		# Add leg tags in sequence (654, 564, 600, 608, 610, 611, 612, 623, 624)
		# Legs are stored with indexed keys like "654_1", "654_2", etc.
		leg_tags = ["654", "564", "600", "608", "610", "611", "612", "623", "624"]
		leg_numbers = sorted(set(int(k.split('_')[1]) for k in fields.keys() if '_' in k and k.split('_')[0] in leg_tags))
		
		for leg_num in leg_numbers:
			for leg_tag in leg_tags:
				key = f"{leg_tag}_{leg_num}"
				if key in fields:
					message_parts.append(f"{leg_tag}={fields[key]}")
		
		# Add remaining tags (109, 10, etc.)
		final_tags = ["109", "10"]
		for tag in final_tags:
			if tag in fields:
				message_parts.append(f"{tag}={fields[tag]}")
		
		# Add any remaining fields not in the standard order
		processed_tags = set(tag_order + leg_tags + final_tags)
		for tag, value in fields.items():
			if tag not in processed_tags and '_' not in tag:
				message_parts.append(f"{tag}={value}")
		
		# Join with SOH character (ASCII 1)
		return '\x01'.join(message_parts) + '\x01'
	
	# Below function formats FIX message for readability
	def format_message_readable(self, fix_message: str) -> str:
		return fix_message.replace('\x01', '')
	
	# Below function generates synthetic option contract data
	def _generate_synthetic_option(self, symbol: str) -> Dict:
		today = datetime.now(timezone.utc)
		next_friday = today
		days_ahead = 4 - today.weekday()  # Friday is day 4
		if days_ahead <= 0:
			days_ahead += 7
		next_friday = today + pd.Timedelta(days=days_ahead)
		strike_price = round(random.uniform(50, 200), 2)
		print(f"  ✓ {symbol}: Using synthetic option (exp: {next_friday.strftime('%Y-%m-%d')}, strike: {strike_price})")
		
		return {
			"symbol": symbol,
			"expiration_date": next_friday.strftime("%Y-%m-%d"),
			"exp_yyyymm": next_friday.strftime("%Y%m"),
			"strike_price": strike_price,
			"option_type": "C",
			"exp_date_tag205": next_friday.strftime("%Y%m%d"),
			"is_live": False
		}
	
	# Below function calculates FIX checksum in 3 digit format
	def calculate_checksum(self, message: str) -> str:
		checksum = sum(ord(c) for c in message) % 256
		return f"{checksum:03d}"
	
	# Below function generates FIX message for option orders
	def GenerateOptions(self, symbol: str, quantity: int, MPID: str, Account: str,
							   option_contract: Dict,
							   cl_ord_id: Optional[str] = None, 
							   client_id: Optional[str] = None) -> str:
		# Generate timestamps
		sending_time = datetime.now(timezone.utc).strftime("%Y%m%d-%H:%M:%S.%f")[:-3]
		
		# Generate unique IDs if not provided
		if not cl_ord_id:
			cl_ord_id = f"TEST{datetime.now(timezone.utc).strftime('%Y%m%d%H%M%S')}{self.message_sequence:06d}"
		
		if not client_id:
			client_id = f"TEST1{self.message_sequence:06d}"
		
		# Build option symbol (e.g., MSFT 250117C00150000 for call)
		strike_str = f"{option_contract['strike_price']:08.0f}".replace(".", "")
		option_symbol = f"{symbol} {option_contract['exp_date_tag205']}{option_contract['option_type']}{strike_str}"
		
		# Build FIX message for option order
		fix_message = {
			"9": "0",  # BodyLength (placeholder)
			"34": str(self.message_sequence),  # MsgSeqNum
			"52": sending_time,  # SendingTime
			"109": client_id,  # ClientID
			"115": MPID,  # OnBehalfOfCompID
			"1": Account,  # Account
			"11": cl_ord_id,  # ClOrdID
			"21": "1",  # HandlInst
			"38": str(quantity),  # OrderQty
			"55": symbol,  # UnderlyingSymbol
			"60": sending_time,  # TransactTime
			"167": "OPT",  # SecurityType = Option
			"200": option_contract["exp_yyyymm"],  # MaturityMonthYear (Tag 200: YYYYMM from OptionTags format)
			"201": self.config.get("OptionTags", {}).get("201", "0"),  # PutOrCall (Tag 201 - from OptionTags)
			"202": str(option_contract["strike_price"]),  # StrikePrice (Tag 202)
			"203": self.config.get("OptionTags", {}).get("203", "0"),  # MaturityDay (Tag 203 - from OptionTags)
			"204": self.config.get("OptionTags", {}).get("204", "0"),  # CouponPaymentDay (Tag 204 - from OptionTags)
			"205": self.config.get("OptionTags", {}).get("205", option_contract["exp_date_tag205"]),  # MaturityDate (Tag 205: YYYYMMDD - from OptionTags)
		}
		
		# Add config-based tags
		for tag in self.config.get("TagValues", {}):
			if tag not in fix_message:  # Don't override
				fix_message[tag] = self.config["TagValues"][tag]
		
		# Handle price tags based on OrdType (Tag 40)
		# Get order type from config (defaults to "1" = Market)
		ord_type = self.config.get("TagValues", {}).get("40", "1")
		
		# Add price for limit orders (40=2) and stop-limit orders (40=4)
		if ord_type in ["2", "4"]:
			fix_message["44"] = str(round(random.uniform(0.10, 50), 2))  # Limit price for options
		
		# Add stop price for stop orders (40=3) and stop-limit orders (40=4)
		if ord_type in ["3", "4"]:
			fix_message["99"] = str(round(random.uniform(0.10, 50), 2))  # Stop price for options
		
		# Build message body
		body_fields = {k: v for k, v in fix_message.items() if k not in ["8", "9", "10"]}
		body = self.build_fix_string(body_fields)
		
		# Calculate body length
		body_length = len(body)
		fix_message["9"] = str(body_length)
		
		# Calculate checksum
		full_message_for_checksum = self.build_fix_string({k: v for k, v in fix_message.items() if k != "10"})
		checksum = self.calculate_checksum(full_message_for_checksum)
		fix_message["10"] = checksum
		
		# Build final message
		final_message = self.build_fix_string(fix_message)
		
		# Increment sequence number
		self.message_sequence += 1
		return final_message
	
	# Below function generates FIX message for multi-leg option strategies
	def generate_multileg_message(self, symbol: str, quantity: int, MPID: str, Account: str,
								 cl_ord_id: Optional[str] = None,
								 client_id: Optional[str] = None) -> str:
		# Generate timestamps
		sending_time = datetime.now(timezone.utc).strftime("%Y%m%d-%H:%M:%S.%f")[:-3]
		sending_date = datetime.now(timezone.utc).strftime("%Y%m%d")
		
		# Generate unique IDs if not provided
		if not cl_ord_id:
			cl_ord_id = f"TEST{datetime.now(timezone.utc).strftime('%Y%m%d%H%M%S')}{self.message_sequence:06d}"
		
		if not client_id:
			client_id = f"TEST1{self.message_sequence}"
		
		# Get configured number of legs
		multileg_count = self.config.get('multiLegCount', 2)
		
		# Validate max 4 legs
		if multileg_count > 4:
			raise ValueError("Velocity supports max 4 legs in a MLEG order")
		
		# Generate legs dynamically - alternate between BUY (side 1) and SELL (side 2)
		legs = []
		for i in range(multileg_count):
			side = "1" if i % 2 == 0 else "2"  # Alternate: BUY, SELL, BUY, SELL
			legs.append({
				"side": side,
				"strikeOffset": i * 5,  # Offset increases with each leg
				"callPut": "C" if i < 2 else "P"  # First 2 legs = Call, rest = Put
			})
		
		# Base option contract for all legs
		base_option = self._generate_synthetic_option(symbol)
		base_strike = base_option["strike_price"]
		
		# Build FIX message with exact sequence from example
		fix_message = {
			"8": "FIX.4.2",           # BeginString
			"9": "0",                 # BodyLength (placeholder)
			"35": "AB",               # MsgType = Application Binary (for multi-leg)
			"34": str(self.message_sequence),  # MsgSeqNum
			"49": self.config.get("TagValues", {}).get("49", "HUMZAUAT"),  # SenderCompID
			"52": sending_time,       # SendingTime
			"56": self.config.get("TagValues", {}).get("56", "VELOUAT"),  # TargetCompID
			"115": self.config.get("TagValues", {}).get("115", "TEST"),   # OnBehalfOfCompID
			"1": Account,             # Account
			"11": cl_ord_id,          # ClOrdID
			"38": str(quantity),      # OrderQty
			"40": self.config.get("TagValues", {}).get("40", "2"),  # OrdType
			"21": self.config.get("TagValues", {}).get("21", "2"),  # HandlInst
			"54": self.config.get("TagValues", {}).get("54", "1"),  # Side
			"55": symbol,             # Symbol
			"59": self.config.get("TagValues", {}).get("59", "0"),  # TimeInForce
			"60": sending_time,       # TransactTime
			"100": self.config.get("TagValues", {}).get("100", "VELO"),  # ExecBroker
			"167": "MLEG",            # SecurityType = Multi-leg
			"204": self.config.get("MultiLegLegTags", {}).get("204", "0"),  # CouponPaymentDay (configurable)
			"439": "294",             # MaturityMonthYear (example value)
			"440": "ACCT1",           # SecurityAltID (example account)
			"555": str(len(legs)),    # NoLegs
			"109": client_id,         # ClientID
		}
		
		# Handle price tags based on OrdType (Tag 40)
		ord_type = self.config.get("TagValues", {}).get("40", "2")
		
		# Add price for limit orders (40=2) and stop-limit orders (40=4)
		if ord_type in ["2", "4"]:
			fix_message["44"] = str(round(random.uniform(0.10, 50), 2))  # Price
		
		# Add stop price for stop orders (40=3) and stop-limit orders (40=4)
		if ord_type in ["3", "4"]:
			fix_message["99"] = str(round(random.uniform(0.10, 50), 2))  # Stop price
		
		# Add legs with exact tag sequence from example
		leg_counter = 1
		for idx, leg in enumerate(legs):
			leg_strike = base_strike + leg.get("strikeOffset", 0)
			leg_put_call = leg.get("callPut", "C")  # Default to Call
			
			# Get leg-specific config values (support array format for per-leg variation)
			leg_tag_564_config = self.config.get("MultiLegLegTags", {}).get("564", "O")
			leg_tag_608_config = self.config.get("MultiLegLegTags", {}).get("608", "OC")
			leg_tag_610_config = self.config.get("MultiLegLegTags", {}).get("610", base_option["exp_yyyymm"])
			leg_tag_611_config = self.config.get("MultiLegLegTags", {}).get("611", sending_date)
			leg_tag_624_config = self.config.get("MultiLegLegTags", {}).get("624", "1")
			
			# If array format, use per-leg value; otherwise use single value for all legs
			leg_tag_564 = leg_tag_564_config[idx] if isinstance(leg_tag_564_config, list) and idx < len(leg_tag_564_config) else leg_tag_564_config
			leg_tag_608 = leg_tag_608_config[idx] if isinstance(leg_tag_608_config, list) and idx < len(leg_tag_608_config) else leg_tag_608_config
			leg_tag_610 = leg_tag_610_config[idx] if isinstance(leg_tag_610_config, list) and idx < len(leg_tag_610_config) else leg_tag_610_config
			leg_tag_611 = leg_tag_611_config[idx] if isinstance(leg_tag_611_config, list) and idx < len(leg_tag_611_config) else leg_tag_611_config
			leg_tag_624 = leg_tag_624_config[idx] if isinstance(leg_tag_624_config, list) and idx < len(leg_tag_624_config) else leg_tag_624_config
			
			# Leg tags in exact sequence: 654, 564, 600, 608, 610, 611, 612, 623, 624
			# Append leg index to make tags unique for repeating groups
			fix_message[f"654_{leg_counter}"] = str(leg_counter)            # LegStatusCode
			fix_message[f"564_{leg_counter}"] = leg_tag_564                 # LegOrderStatus (configurable)
			fix_message[f"600_{leg_counter}"] = symbol                      # LegSymbol
			fix_message[f"608_{leg_counter}"] = leg_tag_608                 # LegSecurityIDSource (configurable)
			fix_message[f"610_{leg_counter}"] = leg_tag_610                 # LegMaturityMonthYear (configurable)
			fix_message[f"611_{leg_counter}"] = leg_tag_611                 # LegMaturityDate (configurable)
			fix_message[f"612_{leg_counter}"] = f"{leg_strike:.3f}"         # LegStrikePrice (3 decimals)
			fix_message[f"623_{leg_counter}"] = str(leg_counter)            # LegRatio
			fix_message[f"624_{leg_counter}"] = leg_tag_624                 # LegSide (configurable)
			
			leg_counter += 1
		
		fix_message["10"] = "0"  # Checksum (placeholder)
		
		# Build message body
		body_fields = {k: v for k, v in fix_message.items() if k not in ["8", "9", "10"]}
		body = self.build_fix_string(body_fields)
		
		# Calculate body length
		body_length = len(body)
		fix_message["9"] = str(body_length)
		
		# Calculate checksum
		full_message_for_checksum = self.build_fix_string({k: v for k, v in fix_message.items() if k != "10"})
		checksum = self.calculate_checksum(full_message_for_checksum)
		fix_message["10"] = checksum
		
		# Build final message
		final_message = self.build_fix_string(fix_message)
		
		# Increment sequence number
		self.message_sequence += 1
		return final_message
	
	# Below function parses Excel and generates FIX messages
	def ExcelParser(self, excel_file: str, output_file: str = None) -> List[str]:
		df = self.read_excel(excel_file)
		
		# Get message count from config
		message_count = int(self.config.get('messageCount', 0))
		if message_count <= 0:
			message_count = len(df)
		
		# Check if option orders should be generated
		generate_options = self.config.get('generateOptions', False)
		generate_multileg = self.config.get('generateMultiLeg', False)
		
		fix_messages = []
		readable_messages = []
		
		# Check if logging timestamps is enabled
		enable_log_time = self.config.get('enablelogtime', False)
	
		print(f"\nGenerating {message_count} FIX messages...")
		print(f"generateOptions config value: {generate_options}")
		print(f"generateMultiLeg config value: {generate_multileg}")
		if generate_options:
			print("Option order mode: ENABLED")
		else:
			print("Option order mode: DISABLED - Generating stock orders only")
		print("-" * 60)
		
		for msg_idx in range(message_count):
			row_idx = msg_idx % len(df)
			row = df.iloc[row_idx]
			
			symbol = str(row['Symbol']).strip()
			quantity = int(row['Quantity'])
			MPID = str(row['MPID']).strip()
			Account = str(row['Account']).strip()
			
			# Read Excel-configurable tags (use None if column doesn't exist)
			exec_inst = str(row['Tag18']).strip() if 'Tag18' in df.columns else None
			tag_9416 = str(row['Tag9416']).strip() if 'Tag9416' in df.columns else None
			tag_9303 = str(row['Tag9303']).strip() if 'Tag9303' in df.columns else None
			tag_9479 = str(row['Tag9479']).strip() if 'Tag9479' in df.columns else None
			tag_19479 = str(row['Tag19479']).strip() if 'Tag19479' in df.columns else None
			time_in_force = str(row['Tag59']).strip() if 'Tag59' in df.columns else None
			tag_8000 = str(row['Tag8000']).strip() if 'Tag8000' in df.columns else None
			
			# Generate multi-leg, option, or stock order
			if generate_multileg:
				print(f"  [DEBUG] Generating multi-leg order for {symbol}")
				fix_message = self.generate_multileg_message(symbol, quantity, MPID, Account)
				order_type = "MULTILEG"
				print(f"  ✓ Generated MULTILEG message for {symbol}")
			elif generate_options:
				print(f"  [DEBUG] Generating option order for {symbol}")
				# Generate synthetic option contracts
				option_contract = self._generate_synthetic_option(symbol)
				print(f"  [DEBUG] option_contract result: {option_contract}")
				if option_contract:
					fix_message = self.GenerateOptions(symbol, quantity, MPID, Account, option_contract)
					order_type = "OPTION"
					print(f"  ✓ Generated OPTION message for {symbol}")
				else:
					print(f"  ⚠ option_contract is None for {symbol}, falling back to stock order")
					# Fall back to stock order if option not available
					ord_type = str(self.config["TagValues"]["40"])
					if ord_type == "2":
						price = round(random.uniform(10, 500), 2)
						st_price = None
					elif ord_type == "3":
						st_price = round(random.uniform(10, 500), 2)
						price = None
					elif ord_type == "4":
						price = round(random.uniform(10, 500), 2)
						st_price = round(random.uniform(10, 500), 2)
					else:
						price = None
						st_price = None
						fix_message = self.generate_fix_message(symbol, quantity, MPID, Account, price, st_price,
						                                          exec_inst=exec_inst, tag_9416=tag_9416, tag_9303=tag_9303,
						                                          tag_9479=tag_9479, tag_19479=tag_19479, time_in_force=time_in_force, tag_8000=tag_8000)
					order_type = "STOCK"
			else:
				# Generate stock orders only
				ord_type = str(self.config["TagValues"]["40"])
				
				if ord_type == "2":
					price = round(random.uniform(10, 500), 2)
					st_price = None
				elif ord_type == "3":
					st_price = round(random.uniform(10, 500), 2)
					price = None
				elif ord_type == "4":
					price = round(random.uniform(10, 500), 2)
					st_price = round(random.uniform(10, 500), 2)
				else:
					price = None
					st_price = None
				
				fix_message = self.generate_fix_message(symbol, quantity, MPID, Account, price, st_price,
				                                          exec_inst=exec_inst, tag_9416=tag_9416, tag_9303=tag_9303,
				                                          tag_9479=tag_9479, tag_19479=tag_19479, time_in_force=time_in_force, tag_8000=tag_8000)
				order_type = "STOCK"

			# Add timestamp and OUT prefix if enabled
			if enable_log_time:
				timestamp = datetime.now(timezone.utc).strftime("%Y%m%d-%H:%M:%S.%f")[:-3]
				fix_message = f"{timestamp}  OUT  {fix_message}"
			fix_messages.append(fix_message)
			
			# Create readable version for display
			readable = fix_message.replace('\x01', '')
			readable_messages.append(readable)
			
			print(f"Order {msg_idx + 1}: Symbol={symbol}, Qty={quantity}, Type={order_type}")
			print(f"FIX: {readable[:100]}..." if len(readable) > 100 else f"FIX: {readable}")
			print()
		
		# Save to file if specified
		if output_file:
			with open(output_file, 'w') as f:
				for msg in fix_messages:
					# Convert SOH to pipe delimiter for readability
					readable_msg = self.format_message_readable(msg)
					f.write(readable_msg + '\n')
			print(f"\nFIX messages saved to: {output_file}")
		
		print(f"\nTotal messages generated: {len(fix_messages)}")
		return fix_messages
	
	#def display_config(self):
		"""Display current configuration settings."""
		print("\nCurrent FIX Configuration:")
		print("-" * 40)
		config_descriptions = {
			"8": "BeginString (FIX Version)",
			"35": "MsgType",
			"47": "Rule80A",
			"54": "Side (1=Buy, 2=Sell)",
			"1": "Account",
			"8010": "Cleanup Order Indicator",
			"18": "ExecInst",
			"40": "OrdType (1=Market, 2=Limit, 3=Stop Orders, 4= Stop Limit Orders)",
			"59": "TimeInForce (0=Day)",
			"49": "SenderCompID",
			"56": "TargetCompID",
			"115": "OnBehalfOfCompID"
		}
		
		for tag, value in sorted(self.config.items(), key=lambda x: int(x[0]) if x[0].isdigit() else 9999):
			desc = config_descriptions.get(tag, "Custom Tag")
			print(f"Tag {tag:5} = {value:20} # {desc}")


# Parses the command line arguments and runs the FIX message generation
if __name__ == "__main__":
	import argparse
	arg_parser = argparse.ArgumentParser(
		description='Convert Excel file with Symbol and Quantity to FIX messages'
	)
	arg_parser.add_argument(
		'excel_file',
		nargs='?',
		default=None,
		help='Path to Excel file containing Symbol and Quantity columns (optional, uses config if not provided)'
	)
	arg_parser.add_argument(
		'-o', '--output',
		default=None,
		help='Output file for FIX messages (uses config if not provided)'
	)
	arg_parser.add_argument(
		'-c', '--config',
		default='appsettings.json',
		help='Configuration file path (default: appsettings.json)'
	)
	args = arg_parser.parse_args()
	
	# Initialize parser with config file from args
	parser = FIXMessageMaker(args.config)
	# Use config file paths if args weren't explicitly provided
	excel_file = args.excel_file if args.excel_file else parser.config.get("excelFilePath")
	output_file = args.output if args.output else parser.config.get("outputFilePath", "fix_messages.txt")
	
	# Parse Excel and generate FIX messages
	try:
		fix_messages = parser.ExcelParser(
			excel_file=excel_file,
			output_file=output_file
		)
		
		print("\n" + "=" * 60)
		print("FIX Message Generation Complete!")
		print(f"Generated {len(fix_messages)} FIX messages")
		print(f"Messages saved to: {args.output}")
		
	except Exception as e:
		print(f"Error: {e}")
		import sys
		sys.exit(1)