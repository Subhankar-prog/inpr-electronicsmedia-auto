Feature: Electronics Media Automation

  Scenario: BO - Full Electronics Media Flow
    Given I open Chrome browser
    And I go to "https://stag.secuodsoft.com/inpr/"
    And I wait for page to load

    When I show popup for "SELECT LOGIN TYPE" from Excel
    And I select login data from Excel
    And I solve the captcha
    And I click login from Excel

    Then I should see "Electronic Media" on the page

    When I click "New Request" from Excel
    When I show popup for "SELECT REQUESTING DEPARTMENT" from Excel

    When I check if payment popup is needed
    And I fill electronics form from Excel
    And I click "Add" from Excel
    And I click "Save" from Excel

    Then I should see "Electronic Media Request Added Successfully"

    When I click eye button from Excel
    And I add channels from Excel
    And I create media plan from Excel
    And I create release order from Excel
    And I approve release order from Excel
    And I assign agency from Excel
    And I logout from Excel

    Then I should be on login page