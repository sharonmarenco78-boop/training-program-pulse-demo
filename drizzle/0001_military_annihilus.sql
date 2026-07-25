CREATE TABLE `attendance_records` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`program_id` integer NOT NULL,
	`name` text NOT NULL,
	`agency` text DEFAULT '' NOT NULL,
	`email` text DEFAULT '' NOT NULL,
	`attendance_date` text,
	`attendance_status` text DEFAULT 'Present' NOT NULL,
	`notes` text DEFAULT '' NOT NULL,
	`created_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL,
	FOREIGN KEY (`program_id`) REFERENCES `programs`(`id`) ON UPDATE no action ON DELETE no action
);
--> statement-breakpoint
CREATE INDEX `attendance_program_idx` ON `attendance_records` (`program_id`);
--> statement-breakpoint
CREATE INDEX `attendance_date_idx` ON `attendance_records` (`attendance_date`);
