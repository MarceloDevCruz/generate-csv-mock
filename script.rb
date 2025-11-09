gemfile(true) do
	source 'https://rubygems.org'
	gem 'caxlsx', require: 'axlsx'
	gem 'ffaker'
end

require 'axlsx'
require 'ffaker'
require 'fileutils'

OUTPUT_FILENAME = File.expand_path('users.xlsx', __dir__)

def generate_full_name(min_len = 11, max_len = 99)
	25.times do
		name = FFaker::Name.name.to_s.gsub(/\s+/, ' ').strip
		return name if name.length.between?(min_len, max_len)
	end

	parts = [FFaker::Name.first_name, FFaker::Name.middle_name, FFaker::Name.last_name]
	name = parts.join(' ')
	while name.length < min_len
		parts << FFaker::Name.last_name
		name = parts.join(' ')
	end

	name = name[0, max_len].rstrip
	name
end

Axlsx::Package.new do |pkg|
	pkg.workbook.add_worksheet(name: 'Users') do |sheet|
		sheet.add_row %w[full_name email role]
		1000.times do
			full_name = generate_full_name(11, 99)
			email = FFaker::Internet.unique.email
			role = 'user'
			sheet.add_row [full_name, email, role]
		end
	end

	pkg.serialize(OUTPUT_FILENAME)
end

FFaker::UniqueUtils.clear
