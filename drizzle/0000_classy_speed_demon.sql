CREATE TABLE `audit_log` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`action` text NOT NULL,
	`record_key` text NOT NULL,
	`payload` text DEFAULT '{}' NOT NULL,
	`created_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL
);
--> statement-breakpoint
CREATE TABLE `programs` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`external_id` text NOT NULL,
	`program` text NOT NULL,
	`course_name` text NOT NULL,
	`trainer` text DEFAULT '' NOT NULL,
	`start_date` text,
	`end_date` text,
	`hours` real DEFAULT 0 NOT NULL,
	`location` text DEFAULT '' NOT NULL,
	`contact` text DEFAULT '' NOT NULL,
	`status` text DEFAULT 'Planning' NOT NULL,
	`registration_url` text DEFAULT '' NOT NULL,
	`attendees` integer DEFAULT 0 NOT NULL,
	`purchase_order` text DEFAULT '' NOT NULL,
	`cost` real DEFAULT 0 NOT NULL,
	`pricing_note` text DEFAULT '' NOT NULL,
	`notes` text DEFAULT '' NOT NULL,
	`archived` integer DEFAULT 0 NOT NULL,
	`created_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL,
	`updated_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL
);
--> statement-breakpoint
CREATE UNIQUE INDEX `programs_external_id_unique` ON `programs` (`external_id`);
