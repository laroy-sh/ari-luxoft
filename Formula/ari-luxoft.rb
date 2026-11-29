# Homebrew formula of the Luxoft fork of Azure Resource Inventory.
#
#   brew tap laroy-sh/ari-luxoft https://github.com/laroy-sh/ari-luxoft
#   brew install ari-luxoft
#
# The formula names one commit of this repository, not a branch, so what gets installed is a version someone
# chose. To release a new version, set "revision" to the commit and "version" to the version in
# AzureResourceInventory.psd1; the test suite checks that the two versions agree.
class AriLuxoft < Formula
  desc "Azure Resource Inventory, Luxoft fork: HTML report, drift, checks, manifest"
  homepage "https://github.com/laroy-sh/ari-luxoft"
  url "https://github.com/laroy-sh/ari-luxoft.git",
      revision: "0f921d44e888533e8db97945f97890bf46420f0e"
  version "3.6.16-luxoft1"
  license "MIT"
  head "https://github.com/laroy-sh/ari-luxoft.git", branch: "main"

  depends_on "powershell"

  def install
    libexec.install "AzureResourceInventory.psd1", "AzureResourceInventory.psm1",
                    "dependencies.lock.psd1", "Modules", "LICENSE"
    (libexec/"tools").install "tools/Install-ARIDependencies.ps1"
    (libexec/"app").install "app/Start-ARILuxoft.ps1"

    (bin/"ari-luxoft").write <<~SH
      #!/bin/bash
      # Starts the guided run of the Luxoft fork of Azure Resource Inventory.
      if [ "${1:-}" = "--version" ]; then echo "ari-luxoft #{version}"; exit 0; fi
      exec "#{Formula["powershell"].opt_bin}/pwsh" -NoLogo -NoProfile -File "#{libexec}/app/Start-ARILuxoft.ps1" "$@"
    SH
    chmod 0755, bin/"ari-luxoft"
  end

  def caveats
    <<~EOS
      Start a guided run with:
        ari-luxoft

      The first run offers to install the Az modules the inventory needs, for your user,
      in the versions pinned in dependencies.lock.psd1, from the PowerShell Gallery.

      Reports are written to ~/AzureResourceInventory. Parameters are listed by:
        pwsh -Command "Get-Help #{opt_libexec}/app/Start-ARILuxoft.ps1 -Full"
    EOS
  end

  test do
    assert_equal "ari-luxoft #{version}", shell_output("#{bin}/ari-luxoft --version").strip
    assert_equal "ari-luxoft #{version}", shell_output("#{bin}/ari-luxoft -Version").strip
    output = shell_output("#{bin}/ari-luxoft -TenantID nonsense -NonInteractive", 2)
    assert_match "neither a tenant ID nor a domain name", output
  end
end
